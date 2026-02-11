// --- File: updateAssignmentsSheet.gs ---
//
// Server-side helpers for the "Assignments" sheet.
//
// Dependencies (existing elsewhere in the project):
//  - Global spreadsheet `ss`
//  - validateToken(token), getManagerNameByToken(token), initUserSessionPage(token)
//  - getEmployeeData(requestedCols = [], filters = {})              (from updateEmployeeSheet.gs)
//  - capsule_getSnapshot(), capsule_getProjectPeople(projectId)     (from capsuleApi.gs)
//
// Notes:
//  - Create-from-form appends rows using submitNewAssignmentsData({ type:"newRow", items:[...] })
//  - Each sheet row = one employee, one working day
//
// Composite key used for matching rows (upsertRows):
//   ass_assCode + ass_assDay + ass_empCode

// ===================================================================
// 1) Header map
// ===================================================================
const ASSIGNMENTS_HEADER_MAP = [
  { heading: "Timestamp", short: "ass_ts", type: "timestamp", permission: "newRowOnly" },
  { heading: "Assignment Code", short: "ass_assCode", type: "string", permission: "newRowANDeditRow" },
  { heading: "Active", short: "ass_active", type: "checkbox", permission: "newRowANDeditRow" },
  { heading: "Assignment Day", short: "ass_assDay", type: "string", permission: "newRowANDeditRow" },
  { heading: "Employee Code", short: "ass_empCode", type: "string", permission: "newRowANDeditRow" },
  { heading: "Employee Name", short: "ass_empName", type: "string", permission: "readOnly" },
  { heading: "Employee Mobile", short: "ass_empMobile", type: "string", permission: "readOnly" },
  { heading: "Lead Employee", short: "ass_leadEmp", type: "checkbox", permission: "newRowANDeditRow" },
  { heading: "Start Date", short: "ass_stDate", type: "date", permission: "newRowANDeditRow" },
  { heading: "Start Day", short: "ass_stDay", type: "string", permission: "readOnly" },
  { heading: "Start Time", short: "ass_stTime", type: "time", permission: "newRowANDeditRow" },
  { heading: "Finish Date", short: "ass_fiDate", type: "date", permission: "newRowANDeditRow" },
  { heading: "Finish Day", short: "ass_finDay", type: "string", permission: "readOnly" },
  { heading: "Finish Time", short: "ass_fiTime", type: "time", permission: "newRowANDeditRow" },
  { heading: "Assignment Type", short: "ass_assType", type: "string", permission: "newRowANDeditRow" },
  { heading: "Client Name", short: "ass_clientName", type: "string", permission: "newRowANDeditRow" },
  { heading: "Client ID", short: "ass_clientID", type: "string", permission: "newRowANDeditRow" },
  { heading: "Project Name", short: "ass_projName", type: "string", permission: "newRowANDeditRow" },
  { heading: "Project ID", short: "ass_projID", type: "string", permission: "newRowANDeditRow" },
  { heading: "Project Address", short: "ass_projAddress", type: "string", permission: "newRowANDeditRow" },
  { heading: "Project Postcode", short: "ass_projPostcode", type: "string", permission: "newRowANDeditRow" },
  { heading: "Sage ID", short: "ass_sageID", type: "string", permission: "newRowANDeditRow" },
  { heading: "Work Description", short: "ass_workDesc", type: "string", permission: "newRowANDeditRow" },
  { heading: "Parking Type", short: "ass_parkType", type: "string", permission: "newRowANDeditRow" },
  { heading: "Parking Description", short: "ass_parkDesc", type: "string", permission: "newRowANDeditRow" },
  { heading: "Shift Type", short: "ass_shiftType", type: "string", permission: "newRowANDeditRow" },
  { heading: "Client Contact Name (Primary)", short: "ass_clientContNamePrimary", type: "string", permission: "newRowANDeditRow" },
  { heading: "Client Contact Mobile (Primary)", short: "ass_clientContMobilePrimary", type: "string", permission: "newRowANDeditRow" },
  { heading: "Client Contact ID (Primary)", short: "ass_clientContIDPrimary", type: "string", permission: "newRowANDeditRow" },
  { heading: "Client Contact Names (Secondary)", short: "ass_clientContNamesSecondary", type: "array", permission: "newRowANDeditRow" },
  { heading: "Client Contact Mobiles (Secondary)", short: "ass_clientContMobilesSecondary", type: "array", permission: "newRowANDeditRow" },
  { heading: "Client Contact ID's (Secondary)", short: "ass_clientContIDsSecondary", type: "array", permission: "newRowANDeditRow" },
  { heading: "RAMS Codes", short: "ass_ramsCodes", type: "array", permission: "newRowANDeditRow" },
  { heading: "DRS Codes", short: "ass_drsCodes", type: "array", permission: "newRowANDeditRow" },
  { heading: "Course Type", short: "ass_courseType", type: "string", permission: "newRowANDeditRow" },
];

// ===================================================================
// 2) Header lookup cache (positions only)
// ===================================================================
let ASSIGNMENTS_HEADER_LOOKUP = null;
let ASSIGNMENTS_HEADER_SIG = null;

function getAssignmentsHeaderLookup() {
  const sh = ss.getSheetByName("Assignments");
  if (!sh) throw new Error("Assignments sheet not found");

  const headers = sh.getRange(1, 1, 1, sh.getLastColumn())
    .getValues()[0]
    .map(h => String(h || "").trim());

  const sig = headers.join("§"); // cheap signature

  if (ASSIGNMENTS_HEADER_LOOKUP && ASSIGNMENTS_HEADER_SIG === sig) {
    return ASSIGNMENTS_HEADER_LOOKUP;
  }

  const lookup = {};
  ASSIGNMENTS_HEADER_MAP.forEach(col => {
    const idx = headers.indexOf(col.heading);
    if (idx !== -1) lookup[col.short] = { col: idx + 1, type: col.type, permission: col.permission };
  });

  ASSIGNMENTS_HEADER_LOOKUP = lookup;
  ASSIGNMENTS_HEADER_SIG = sig;
  return lookup;
}

// ===================================================================
// 3) Normalization / parsing / formatting helpers
// ===================================================================
function _norm(str) {
  if (str == null) return "";
  return String(str).trim().replace(/\s+/g, " ").toLowerCase();
}

function _splitCodesNoSpaces(v) {
  // Accept array or comma/newline-separated string. Output tokens trimmed, no blanks.
  if (v == null || v === "") return [];
  if (Array.isArray(v)) return v.map(x => String(x).trim()).filter(Boolean);

  return String(v)
    .split(/[\n,]/g)
    .map(x => String(x).trim())
    .filter(Boolean);
}

function _joinCodesNoSpaces(v) {
  const arr = _splitCodesNoSpaces(v);
  return arr.length ? arr.join(",") : "";
}

function _asCheckbox(v) {
  return v === true || String(v).toLowerCase() === "true" || String(v).toLowerCase() === "yes";
}

function _parseDMY(val) {
  // Expect DD/MM/YYYY
  if (!val) return "";
  if (val instanceof Date && !isNaN(val)) {
    return new Date(val.getFullYear(), val.getMonth(), val.getDate());
  }
  const parts = String(val).trim().split("/");
  if (parts.length !== 3) return "";
  const d = Number(parts[0]), m = Number(parts[1]), y = Number(parts[2]);
  if (!d || !m || !y) return "";
  const dt = new Date(y, m - 1, d);
  return isNaN(dt) ? "" : dt;
}

function _parseTime(val) {
  // Accept "HH:MM" or Date. Store as Date serial time.
  if (!val) return "";
  if (val instanceof Date && !isNaN(val)) return val;

  const s = String(val).trim();
  const m = s.match(/^(\d{1,2}):(\d{2})$/);
  if (!m) return "";
  const hh = Number(m[1]);
  const mm = Number(m[2]);
  if (isNaN(hh) || isNaN(mm)) return "";
  return new Date(1899, 11, 30, hh, mm, 0);
}

function _formatTimeHHMM(raw, tz) {
  if (!raw) return "";
  const d = new Date(raw);
  if (isNaN(d)) return "";
  return Utilities.formatDate(d, tz, "HH:mm");
}

function _makeKey(assCode, assDay, empCode) {
  return `${String(assCode || "").trim()}|${String(assDay || "").trim()}|${String(empCode || "").trim()}`;
}

function _hasAny(obj, keys) {
  return keys.some(k => Object.prototype.hasOwnProperty.call(obj, k));
}

function _coerceDayForCell_(val) {
  const s = String(val ?? "").trim();
  return /^\d+$/.test(s) ? Number(s) : s;
}

function _forcePlainTextIfCommaNumber_(v) {
  // If the string looks like "123,456,789" (or multiple chunks), Sheets may treat it as a number.
  // Prefixing with an apostrophe forces plain-text storage.
  if (v == null) return "";
  const s = String(v).trim();
  if (!s) return "";

  // digits + commas (optionally spaces around commas)
  const looksNumericWithCommas = /^\d+(?:\s*,\s*\d+)+$/.test(s);
  if (looksNumericWithCommas) {
    return "'" + s.replace(/\s+/g, ""); // keep your canonical no-space format
  }
  return s;
}

function _coerceDigitsToNumber_(val) {
  // If a value is purely digits, store as Number (better numeric sorting in Sheets)
  const s = String(val ?? "").trim();
  if (!s) return "";
  return /^\d+$/.test(s) ? Number(s) : s;
}

function assignments_sortAssignmentsSheet_(sh, lookup) {
  // Sort rows 3..lastRow by:
  //  1) Assignment Code (asc)
  //  2) Assignment Day  (asc)
  //  3) Employee Code   (asc)
  if (!sh) return;

  const lastRow = sh.getLastRow();
  const lastCol = sh.getLastColumn();

  // Keep rows 1&2 fixed (headers + template row)
  if (lastRow < 4) return; // row3 only or empty -> nothing meaningful to sort

  const codeCol = lookup?.ass_assCode?.col;
  const dayCol  = lookup?.ass_assDay?.col;
  const empCol  = lookup?.ass_empCode?.col;

  if (!codeCol || !dayCol || !empCol) {
    throw new Error("Cannot sort Assignments: missing required columns (Assignment Code/Day/Employee Code).");
  }

  // Remove filter so sort can run
  const f = sh.getFilter();
  if (f) f.remove();

  const startRow = 3;
  const numRows = lastRow - 2; // rows 3..lastRow inclusive

  sh.getRange(startRow, 1, numRows, lastCol).sort([
    { column: codeCol, ascending: true },
    { column: dayCol,  ascending: true },
    { column: empCol,  ascending: true }
  ]);
}



/// ===================================================================
// 4) Read helper (UPGRADED: supports dateRange + ymd output)
// ===================================================================

function getAssignmentsData(requestedCols = [], filters = {}, options = {}) {
  const sh = ss.getSheetByName("Assignments");
  if (!sh) return [];

  const lookup = getAssignmentsHeaderLookup();
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return [];

  const colCount = sh.getLastColumn();
  const sheetData = sh.getRange(2, 1, lastRow - 1, colCount).getValues();
  const tz = Session.getScriptTimeZone();

  // Options
  const dateFormat = String(options.dateFormat || "dmy").toLowerCase(); // "dmy" (default) or "ymd"

  const fmtDate = (rawDate) => {
    if (!rawDate) return "";
    const d = new Date(rawDate);
    if (isNaN(d)) return "";
    if (dateFormat === "ymd") return Utilities.formatDate(d, tz, "yyyy-MM-dd");
    return Utilities.formatDate(d, tz, "dd/MM/yyyy");
  };

  const fmtDateTime = (rawDate) => {
    if (!rawDate) return "";
    const d = new Date(rawDate);
    if (isNaN(d)) return "";
    return Utilities.formatDate(d, tz, "dd/MM/yyyy HH:mm:ss");
  };

  // Helper parse for filtering
  const parseYmd = (ymd) => {
    const m = String(ymd || "").trim().match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (!m) return null;
    return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  };

  const parseDmy = (dmy) => {
    const m = String(dmy || "").trim().match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
    if (!m) return null;
    return new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]));
  };

  const dateOnly = (d) => new Date(d.getFullYear(), d.getMonth(), d.getDate());

  // Build rows
  let data = sheetData.map(row => {
    const rowObj = {};
    for (const key in lookup) {
      if (requestedCols.length && !requestedCols.includes(key)) continue;

      const colInfo = lookup[key];
      const raw = row[colInfo.col - 1];
      let val = raw;

      switch (colInfo.type) {
        case "checkbox":
          val = raw === true || String(raw).toLowerCase() === "true" || String(raw).toLowerCase() === "yes";
          break;

        case "timestamp":
        case "datetime":
          val = fmtDateTime(raw);
          break;

        case "date":
          val = fmtDate(raw);
          break;

        case "time":
          val = _formatTimeHHMM(raw, tz);
          break;

        case "array":
          // Stored as comma separated in sheet; return as array for JS clients
          // (If you prefer string, change this to String(raw||""))
          val = _splitCodesNoSpaces(raw);
          break;

        default:
          val = raw != null ? String(raw).trim() : "";
      }

      rowObj[key] = val;
    }
    return rowObj;
  });

  // Filters
  if (filters && Object.keys(filters).length) {

    // 1) activeOnly shortcut
    if (filters.activeOnly === true) {
      data = data.filter(r => r.ass_active === true);
    }

    // 2) dateRange on ass_stDate (start date)
    // Accept either startYmd/endYmd OR startDmy/endDmy
    if (filters.dateRange) {
      const dr = filters.dateRange || {};
      const start =
        dr.startYmd ? parseYmd(dr.startYmd) :
        dr.startDmy ? parseDmy(dr.startDmy) :
        null;

      const end =
        dr.endYmd ? parseYmd(dr.endYmd) :
        dr.endDmy ? parseDmy(dr.endDmy) :
        null;

      if (start && end) {
        const s0 = dateOnly(start);
        const e0 = dateOnly(end);

        data = data.filter(r => {
          const stRaw = r.ass_stDate; // string in either dmy or ymd depending on options
          const st =
            dateFormat === "ymd" ? parseYmd(stRaw) : parseDmy(stRaw);

          if (!st) return false;
          const d0 = dateOnly(st);
          return d0 >= s0 && d0 <= e0;
        });
      }
    }

    // 3) existing equality filters (kept)
    // (ignore dateRange/activeOnly keys so they don't break old behaviour)
    const ignoreKeys = new Set(["dateRange", "activeOnly"]);
    const entries = Object.entries(filters).filter(([k]) => !ignoreKeys.has(k));

    if (entries.length) {
      data = data.filter(row =>
        entries.every(([key, val]) => {
          if (!(key in row)) return false;
          const compareVals = Array.isArray(val) ? val : [val];
          return compareVals.some(v => _norm(row[key]) === _norm(v));
        })
      );
    }
  }

  return data;
}


// ===================================================================
// 5) Write helper (newRow append + upsertRows / batchEdit / EditRow)
// ===================================================================

// Assignment-level fields that must NEVER differ within the same ass_assCode
const ASSIGNMENT_LEVEL_FIELDS = [
  "ass_assType",
  "ass_clientID",
  "ass_clientContNamePrimary",
  "ass_clientContNamesSecondary",
  "ass_clientContIDPrimary",
  "ass_clientContIDsSecondary",
  "ass_clientContMobilePrimary",
  "ass_clientContMobilesSecondary",
  "ass_projID",
  "ass_projAddress",
  "ass_projPostcode",
  "ass_sageID",
  "ass_shiftType",
  "ass_ramsCodes",
  "ass_drsCodes",
];

function _groupContiguousIdxSegments0_(sortedIdxs0) {
  // Input: sorted array of 0-based indices into sheetData
  // Output: array of [startIdx0, endIdx0]
  const segs = [];
  if (!sortedIdxs0 || !sortedIdxs0.length) return segs;

  let s = sortedIdxs0[0];
  let e = s;

  for (let i = 1; i < sortedIdxs0.length; i++) {
    const v = sortedIdxs0[i];
    if (v === e + 1) e = v;
    else { segs.push([s, e]); s = e = v; }
  }
  segs.push([s, e]);
  return segs;
}

function _writeBackChangedRowsInBlocks_(sh, sheetData, colCount, changedRowIdxs) {
  if (!changedRowIdxs || !changedRowIdxs.size) return;

  // ✅ Never allow writing to sheet row 2 (index 0 in sheetData)
  if (changedRowIdxs.has(0)) changedRowIdxs.delete(0);

  const idxList = Array.from(changedRowIdxs).sort((a, b) => a - b);
  if (!idxList.length) return;

  const segs = _groupContiguousIdxSegments0_(idxList);

  segs.forEach(([s0, e0]) => {
    const num = (e0 - s0 + 1);
    const startSheetRow = s0 + 2; // sheetData[0] => sheet row 2
    const block = sheetData.slice(s0, e0 + 1);
    sh.getRange(startSheetRow, 1, num, colCount).setValues(block);
  });
}

function _clearAssignmentsReadonlyColsFull_(sh, lookup) {
  // Preserve row 2 (ARRAYFORMULA/template row). Clear row 3..lastRow only.
  if (!sh || !lookup) return;

  const lastRow = sh.getLastRow();
  if (lastRow < 3) return; // nothing below row 2

  const roShorts = ["ass_empName", "ass_empMobile", "ass_stDay", "ass_finDay"];
  const roCols = roShorts
    .map(s => lookup[s]?.col)
    .filter(c => !!c);

  if (!roCols.length) return;

  const startRow = 3;
  const height = lastRow - 2; // rows 3..lastRow inclusive

  const a1s = roCols.map(col => sh.getRange(startRow, col, height, 1).getA1Notation());

  try {
    sh.getRangeList(a1s).clearContent();
  } catch (e) {
    roCols.forEach(col => sh.getRange(startRow, col, height, 1).clearContent());
  }
}


function submitNewAssignmentsData(formData) {
  try {
    // Validate session token (same style as Register)
    if (!formData || !formData.token || !validateToken(formData.token))
      throw new Error("Invalid or expired session token");

    const managerName = getManagerNameByToken(formData.token);
    if (!managerName) throw new Error("Invalid or expired session token");

    const sh = ss.getSheetByName("Assignments");
    if (!sh) throw new Error("Assignments sheet not found");

    // Ensure no filter interferes with row writes/sort
    const activeFilter = sh.getFilter();
    if (activeFilter) activeFilter.remove();

    const lookup = getAssignmentsHeaderLookup();
    const now = new Date();

    const type = String(formData.type || "").trim();

    // ------------------------------------------------------------
    // A) NEW ROW (batch append only)
    // ------------------------------------------------------------
    if (type === "newRow") {
      const records = Array.isArray(formData.items) && formData.items.length ? formData.items : [formData];
      if (!records.length) return true;

      const colCount = sh.getLastColumn();
      const startRow = sh.getLastRow() + 1;
      const rowsToAppend = [];

      records.forEach(item => {
        const newRow = new Array(colCount).fill("");

        ASSIGNMENTS_HEADER_MAP.forEach(col => {
          const { short, type: colType, permission } = col;
          if (permission === "readOnly") return;
          if (!lookup[short]) return;

          let val = item[short];

          // Numeric-correct ordering in sheet
          if (short === "ass_assDay")  val = _coerceDayForCell_(val);
          if (short === "ass_assCode") val = _coerceDigitsToNumber_(val);
          if (short === "ass_empCode") val = _coerceDigitsToNumber_(val);

          if (short === "ass_ts") val = now;

          if (colType === "array") {
            val = _joinCodesNoSpaces(val);
            // Force plain text for comma-separated numeric IDs (e.g. Capsule people IDs)
            if (short === "ass_clientContIDsSecondary") {
              val = _forcePlainTextIfCommaNumber_(val);
            }
          }
          if (colType === "date") val = _parseDMY(val);
          if (colType === "time") val = _parseTime(val);
          if (colType === "checkbox") val = _asCheckbox(val);

          newRow[lookup[short].col - 1] = (val !== undefined && val !== null) ? val : "";
        });

        rowsToAppend.push(newRow);
      });

      if (!rowsToAppend.length) return true;

      sh.getRange(startRow, 1, rowsToAppend.length, colCount).setValues(rowsToAppend);

      // Copy formatting from Row 2 template
      try {
        const sourceRange = sh.getRange(2, 1, 1, colCount);
        const targetRange = sh.getRange(startRow, 1, rowsToAppend.length, colCount);
        sourceRange.copyTo(targetRange, { formatOnly: true });
      } catch (fmtErr) {
        console.warn("Assignments formatting copy failed:", fmtErr);
      }

      // ✅ Keep sheet ordered (rows 1&2 fixed)
      assignments_sortAssignmentsSheet_(sh, lookup);

      return true;
    }

    // ------------------------------------------------------------
    // B) UPSERT ROWS (preferred)
    // ------------------------------------------------------------
    if (type === "upsertRows" || type === "batchEdit") {
      const items = Array.isArray(formData.items) ? formData.items : [formData];
      if (!items.length) return true;

      // Filter to valid items with composite key fields
      const validItems = items.filter(it =>
        it && it.ass_assCode != null && it.ass_assDay != null && it.ass_empCode != null
      );
      if (!validItems.length) return true;

      const colCount = sh.getLastColumn();
      const lastRow = sh.getLastRow();
      const dataRowCount = Math.max(0, lastRow - 1);

      // Single read for mapping + batch updates
      const sheetData = dataRowCount
        ? sh.getRange(2, 1, dataRowCount, colCount).getValues()
        : [];

      // Build key maps
      const keyToIdx = new Map();      // compositeKey -> index (0-based into sheetData)
      const codeToIdxs = new Map();    // ass_assCode -> indices[] (0-based into sheetData)

      const assCodeCol = lookup.ass_assCode?.col;
      const assDayCol  = lookup.ass_assDay?.col;
      const empCodeCol = lookup.ass_empCode?.col;

      if (!assCodeCol || !assDayCol || !empCodeCol) {
        throw new Error("Assignments sheet missing required key columns (Assignment Code/Day/Employee Code).");
      }

      for (let i = 0; i < sheetData.length; i++) {
        const row = sheetData[i];
        const assCode = row[assCodeCol - 1];
        const assDay  = row[assDayCol - 1];
        const empCode = row[empCodeCol - 1];

        if (assCode === "" || assCode == null) continue;
        if (assDay === "" || assDay == null) continue;
        if (empCode === "" || empCode == null) continue;

        const key = _makeKey(assCode, assDay, empCode);
        keyToIdx.set(key, i);

        const codeKey = String(assCode).trim();
        if (!codeToIdxs.has(codeKey)) codeToIdxs.set(codeKey, []);
        codeToIdxs.get(codeKey).push(i);
      }

      // Determine writable columns once (ignore readOnly)
      const writableCols = ASSIGNMENTS_HEADER_MAP
        .filter(c => c.permission === "newRowANDeditRow" || c.permission === "newRowOnly")
        .map(c => ({
          short: c.short,
          col: lookup[c.short]?.col,
          type: c.type,
          permission: c.permission
        }))
        .filter(c => !!c.col);

      // Stage assignment-level overrides per ass_assCode
      const assCodeToAssignmentOverrides = new Map();

      validItems.forEach(item => {
        const code = String(item.ass_assCode).trim();
        if (!code) return;

        if (_hasAny(item, ASSIGNMENT_LEVEL_FIELDS)) {
          if (!assCodeToAssignmentOverrides.has(code)) assCodeToAssignmentOverrides.set(code, {});
          const bucket = assCodeToAssignmentOverrides.get(code);

          ASSIGNMENT_LEVEL_FIELDS.forEach(f => {
            if (!Object.prototype.hasOwnProperty.call(item, f)) return;

            let v = item[f];
            if (f === "ass_clientContIDsSecondary" || f === "ass_ramsCodes" || f === "ass_drsCodes") {
              v = _joinCodesNoSpaces(v);
              if (f === "ass_clientContIDsSecondary") v = _forcePlainTextIfCommaNumber_(v);
            } else {
              v = (v !== undefined && v !== null) ? String(v).trim() : "";
            }
            bucket[f] = v;
          });
        }
      });

      const rowsToAppend = [];
      const changedRowIdxs = new Set();

      let appendedStartRow = 0;
      let appendedCount = 0;

      function applyItemToRowArray_(rowArr, item, forceOverrides) {
        writableCols.forEach(wc => {
          // Only ass_ts is allowed from newRowOnly in this context
          if (wc.permission === "newRowOnly" && wc.short !== "ass_ts") return;

          const hasField = Object.prototype.hasOwnProperty.call(item, wc.short);
          const forcedField = forceOverrides && Object.prototype.hasOwnProperty.call(forceOverrides, wc.short);

          if (!forcedField && !hasField) return;

          let val = forcedField ? forceOverrides[wc.short] : item[wc.short];

          // Numeric-correct day ordering in sheet
          if (wc.short === "ass_assDay") val = _coerceDayForCell_(val);

          if (wc.short === "ass_ts") val = now;

          if (wc.type === "array") {
            val = _joinCodesNoSpaces(val);
            if (wc.short === "ass_clientContIDsSecondary") {
              val = _forcePlainTextIfCommaNumber_(val);
            }
          }
          if (wc.type === "date") val = _parseDMY(val);
          if (wc.type === "time") val = _parseTime(val);
          if (wc.type === "checkbox") val = _asCheckbox(val);

          rowArr[wc.col - 1] = (val !== undefined && val !== null) ? val : "";
        });
      }

      // Process each item as an UPSERT
      validItems.forEach(item => {
        const assCode = String(item.ass_assCode).trim();

        const assDayRaw = String(item.ass_assDay).trim();
        const empCode = String(item.ass_empCode).trim();

        // For composite key, keep string
        const assDayKey = assDayRaw;

        // For sheet cell, use numeric if possible
        const assDayCellValue = _coerceDayForCell_(assDayRaw);

        const key = _makeKey(assCode, assDayKey, empCode);
        const overrides = assCodeToAssignmentOverrides.get(assCode) || null;

        if (keyToIdx.has(key)) {
          // Existing row -> update
          const idx = keyToIdx.get(key);
          const rowArr = sheetData[idx];

          applyItemToRowArray_(rowArr, item, overrides);

          // Force key fields
          rowArr[assCodeCol - 1] = _coerceDigitsToNumber_(assCode);
          rowArr[assDayCol - 1]  = assDayCellValue;
          rowArr[empCodeCol - 1] = _coerceDigitsToNumber_(empCode);

          changedRowIdxs.add(idx);
        } else {
          // Missing row -> append new
          const newRow = new Array(colCount).fill("");

          applyItemToRowArray_(newRow, item, overrides);

          // Force key fields
          newRow[assCodeCol - 1] = _coerceDigitsToNumber_(assCode);
          newRow[assDayCol - 1]  = assDayCellValue;
          newRow[empCodeCol - 1] = _coerceDigitsToNumber_(empCode);

          // Force timestamp on create
          if (lookup.ass_ts?.col) newRow[lookup.ass_ts.col - 1] = now;

          rowsToAppend.push(newRow);
        }
      });

      // Enforce assignment-level consistency across ALL existing rows (for each assCode with overrides)
      assCodeToAssignmentOverrides.forEach((overrides, assCode) => {
        const idxs = codeToIdxs.get(assCode) || [];
        idxs.forEach(idx => {
          const rowArr = sheetData[idx];

          Object.keys(overrides).forEach(f => {
            const col = lookup[f]?.col;
            if (!col) return;
            rowArr[col - 1] = overrides[f];
          });

          changedRowIdxs.add(idx);
        });

        // Also enforce on appended rows for same code
        rowsToAppend.forEach(r => {
          const rCode = String(r[assCodeCol - 1] || "").trim();
          if (rCode !== assCode) return;

          Object.keys(overrides).forEach(f => {
            const col = lookup[f]?.col;
            if (!col) return;
            r[col - 1] = overrides[f];
          });
        });
      });

      // Write back changed existing rows (FAST: contiguous blocks)
      _writeBackChangedRowsInBlocks_(sh, sheetData, colCount, changedRowIdxs);

      // Append new rows (batched)
      if (rowsToAppend.length) {
        const startRow = sh.getLastRow() + 1;

        // ✅ actually write the rows
        sh.getRange(startRow, 1, rowsToAppend.length, colCount).setValues(rowsToAppend);

        // ✅ record what we appended (in outer scope vars)
        appendedStartRow = startRow;
        appendedCount = rowsToAppend.length;

        // Copy formatting from Row 2 template
        try {
          const sourceRange = sh.getRange(2, 1, 1, colCount);
          const targetRange = sh.getRange(startRow, 1, rowsToAppend.length, colCount);
          sourceRange.copyTo(targetRange, { formatOnly: true });
        } catch (fmtErr) {
          console.warn("Assignments formatting copy failed:", fmtErr);
        }
      }

      // ✅ Simple + fast: clear the 4 read-only columns for the whole sheet (data rows only)
      _clearAssignmentsReadonlyColsFull_(sh, lookup);

      // ✅ Only sort if we appended (this is the case that breaks "last row = latest code")
      if (appendedCount > 0) {
        assignments_sortAssignmentsSheet_(sh, lookup);
      }

      return true;
    }

    throw new Error("Invalid type for submitNewAssignmentsData.");
  } catch (err) {
    return { error: err.message };
  }
}

// ===================================================================
// 6) Create Assignment page helpers (bootstrap + createFromForm)
// ===================================================================

/**
 * Next assignment code.
 * Uses the last populated row's "Assignment Code" and increments by 1.
 * Assumes the last row contains the latest code.
 */
function assignments_nextAssignmentCode_() {
  const sh = ss.getSheetByName("Assignments");
  if (!sh) throw new Error("Assignments sheet not found");

  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const codeCol = headers.indexOf("Assignment Code") + 1; // 1-based
  if (codeCol < 1) throw new Error('Column "Assignment Code" not found');

  const lastRow = sh.getLastRow();
  if (lastRow < 2) return "1";

  const lastCode = Number(sh.getRange(lastRow, codeCol).getValue());
  return String((isNaN(lastCode) ? 0 : lastCode) + 1);
}

/**
 * Bootstrap for createAssignment.html
 * Returns:
 *  - permissions
 *  - capsule snapshot (orgs/projects)
 *  - employees list (filtered)
 */
function assignments_getCreatePageBootstrap(payload) {
  // Allow old style calls for safety: (token) or ({ token, bumpCapsuleCache })
  const token = (payload && typeof payload === 'object') ? payload.token : payload;
  const bumpCapsuleCache = !!(payload && typeof payload === 'object' && payload.bumpCapsuleCache);

  if (!token || !validateToken(token)) return { error: "Invalid or expired session token" };
  if (!getManagerNameByToken(token)) return { error: "Invalid or expired session token" };

  const session = initUserSessionPage(token);
  if (!session || session.error) return { error: session?.error || "Session error" };

  const perms = session.permissions || {};
  if (!perms.editAssignments) return { error: "NO_PERMISSION" };

  // ✅ Bump cache buster ONLY when the client explicitly requests it (i.e. full page load)
  if (bumpCapsuleCache) {
    try { capsule_bumpCacheBuster(); } catch (e) {}
  }

  // Capsule snapshot (orgs + projects), cached server-side already (but now invalidated by bump)
  const snap = capsule_getSnapshot(); // { orgs, projects }
  const orgs = (snap && snap.orgs) ? snap.orgs : [];
  const projects = (snap && snap.projects) ? snap.projects : [];

  // Employees (from Employees sheet)
  const employeesRaw = getEmployeeData([], {}) || [];

  const employees = employeesRaw
    .map(r => {
      const id = String(r.uid || "").trim();
      const name = String(r.fullName || "").trim();

      const deactivated =
        (r.deactivated === true || String(r.deactivated).toLowerCase() === "true" || String(r.deactivated).toLowerCase() === "yes");

      const recieveAssignments =
        (r.recieveAssignments === true || String(r.recieveAssignments).toLowerCase() === "true" || String(r.recieveAssignments).toLowerCase() === "yes");

      return { id, name, deactivated, recieveAssignments, _raw: r };
    })
    .filter(e => e.id && e.name)
    .filter(e => !e.deactivated)
    .filter(e => e.recieveAssignments === true || e._raw?.recieveAssignments === "" || e._raw?.recieveAssignments == null)
    .map(e => ({ id: e.id, name: e.name }))
    .sort((a, b) => a.name.localeCompare(b.name));

  return {
    ok: true,
    user: session.name || "",
    permissions: perms,
    capsule: { orgs, projects },
    employees
  };
}


/**
 * Creates assignment rows from the createAssignment.html form payload.
 * Appends rows via submitNewAssignmentsData({ type:"newRow", items })
 */
function assignments_createFromForm(payload) {
  try {
    if (!payload || !payload.token || !validateToken(payload.token)) throw new Error("Invalid session");
    if (!getManagerNameByToken(payload.token)) throw new Error("Invalid session");

    const session = initUserSessionPage(payload.token);
    if (!session || session.error) throw new Error("Session error");

    const perms = session.permissions || {};
    if (!perms.editAssignments) throw new Error("NO_PERMISSION");

    const f = payload.form || {};

    // NOTE: Client now sends "assType" (Assignment Type).
    // Keeping these for backward compatibility if older clients still send them.
    const specialStatus = String(f.specialStatus || "").trim();
    const courseType    = String(f.courseType || "").trim();
    const isSpecial     = !!specialStatus;

    // Assumed valid & complete (validated client-side)
    let clientId     = String(f.clientId || "").trim();
    let clientName   = String(f.clientName || "").trim();
    let projectId    = String(f.projectId || "").trim();
    let projectName  = String(f.projectName || "").trim();

    const projectAddress  = String(f.projectAddress  || "").trim();
    const projectPostcode = String(f.projectPostcode || "").trim();
    const projectSageId   = String(f.projectSageId   || "").trim();

    const leadEmpCode  = String(f.leadEmpCode || "").trim();
    const leadEmpName  = String(f.leadEmpName || "").trim();

    const otherEmp      = Array.isArray(f.otherEmployees) ? f.otherEmployees : [];
    const otherEmpCodes = otherEmp.map(x => String(x.code || "").trim()).filter(Boolean);
    const otherEmpNames = otherEmp.map(x => String(x.name || "").trim()).filter(Boolean);

    const shiftType    = String(f.shiftType || "Day").trim() || "Day";
    const startDate    = String(f.startDate || "").trim(); // yyyy-mm-dd
    const endDate      = String(f.endDate || "").trim();   // yyyy-mm-dd
    const startTime    = String(f.startTime || "08:00").trim() || "08:00";
    const finishTime   = String(f.finishTime || "16:30").trim() || "16:30";
    const workWeekends = !!f.workWeekends;

    const assType      = String(f.assType || "Builders Works").trim() || "Builders Works";
    const workDesc     = String(f.workDesc || "").trim();

    const parkType     = String(f.parkType || "").trim();
    const parkDesc     = String(f.parkDesc || "").trim();

    let primaryContactId   = String(f.primaryContactId || "").trim();
    let primaryContactName = String(f.primaryContactName || "").trim();
    let primaryContactMobile = String(f.primaryContactMobile || "").trim();
    if (!primaryContactMobile) primaryContactMobile = "NA";

    const secondaryContacts = Array.isArray(f.secondaryContacts) ? f.secondaryContacts : [];

    const sec = secondaryContacts
      .map(x => {
        const id = String(x.id || "").trim();
        const name = String(x.name || "").trim();

        // Force a non-blank placeholder so arrays stay aligned through join/split.
        let mobile = String(x.mobile ?? "").trim();
        if (!mobile) mobile = "NA";

        return { id, name, mobile };
      })
      .filter(x => x.id && x.name); // keep only valid contacts, as a unit

    let secondaryIds     = sec.map(x => x.id);
    let secondaryNames   = sec.map(x => x.name);
    let secondaryMobiles = sec.map(x => x.mobile); // stays aligned, including blanks


    const ramsCodes = Array.isArray(f.ramsCodes) ? f.ramsCodes : [];

    // If you no longer use "specialStatus" in the client, you can remove this block.
    // Leaving it here keeps compatibility with older clients.
    if (isSpecial) {
      if (specialStatus === "Training Course") {
        clientName  = "Training Course";
        projectName = courseType || "NA";
      } else {
        clientName  = specialStatus;
        projectName = "NA";
      }

      clientId = "NA";
      projectId = "NA";

      primaryContactId = "NA";
      primaryContactName = "NA";

      secondaryIds = ["NA"];
      secondaryNames = ["NA"];

      primaryContactMobile = "NA";
      secondaryMobiles = ["NA"];
    }

    // Store raw IDs exactly as provided
    const clientIDStored     = clientId;
    const projIDStored       = projectId;
    const primaryIDStored    = primaryContactId || "";
    const secondaryIDsStored = secondaryIds;

    // ------------------------------------------------------------
    // Schedule parsing + correct per-shift date building
    // ------------------------------------------------------------

    // Parse yyyy-mm-dd (assumed valid)
    const toDate = (ymd) => {
      const m = String(ymd).match(/^(\d{4})-(\d{2})-(\d{2})$/);
      if (!m) throw new Error("Invalid date format (expected yyyy-mm-dd).");
      return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
    };

    const addDays = (dt, n) => {
      const d = new Date(dt.getFullYear(), dt.getMonth(), dt.getDate());
      d.setDate(d.getDate() + Number(n || 0));
      return d;
    };

    const isWeekend = (dt) => {
      const day = dt.getDay(); // 0 Sun .. 6 Sat
      return day === 0 || day === 6;
    };

    const timeToMins = (hhmm) => {
      const m = String(hhmm || "").match(/^(\d{1,2}):(\d{2})$/);
      if (!m) return NaN;
      const hh = Number(m[1]);
      const mm = Number(m[2]);
      if (hh < 0 || hh > 23 || mm < 0 || mm > 59) return NaN;
      return hh * 60 + mm;
    };

    const st = toDate(startDate);
    const en = toDate(endDate);

    // Determine if the time selection crosses midnight
    const stM = timeToMins(startTime);
    const fiM = timeToMins(finishTime);
    if (!Number.isFinite(stM) || !Number.isFinite(fiM)) {
      throw new Error("Invalid Start/Finish time format (expected HH:MM).");
    }

    const crossesMidnight = (fiM < stM);

    // ✅ Enforce your new rule:
    // Night shift + startDate == endDate => times must NOT cross midnight
    if (shiftType === "Night") {
      const sameDay = (st.getFullYear() === en.getFullYear()
                    && st.getMonth() === en.getMonth()
                    && st.getDate() === en.getDate());

      if (sameDay && crossesMidnight) {
        throw new Error("Night shift with the same Start and End date cannot cross midnight. Please adjust times or dates.");
      }
    }

    // Build list of "shifts" (each shift produces 1 row per employee)
    // Each shift has a start date and finish date.
    //
    // Rules:
    // - Day shift: inclusive dates, finish date = start date
    // - Night shift:
    //   - if crosses midnight: interpret endDate as the FINAL finish date,
    //     so shift START dates run from startDate .. (endDate - 1) inclusive
    //     and each finish date is start+1.
    //   - if does NOT cross midnight: treat like Day shift (same-day)
    const shifts = [];

    if (shiftType === "Night" && crossesMidnight) {
      // Example: Start 27, End 29 => shifts start on 27 & 28 (2 shifts)
      const lastStart = addDays(en, -1);

      for (let cur = new Date(st.getFullYear(), st.getMonth(), st.getDate());
           cur <= lastStart;
           cur.setDate(cur.getDate() + 1)) {

        if (!workWeekends && isWeekend(cur)) continue;

        const sDate = new Date(cur.getFullYear(), cur.getMonth(), cur.getDate());
        const fDate = addDays(sDate, 1);

        shifts.push({ sDate, fDate });
      }
    } else {
      // Day shift OR night shift that does not cross midnight: inclusive range, same-day finish
      for (let cur = new Date(st.getFullYear(), st.getMonth(), st.getDate());
           cur <= en;
           cur.setDate(cur.getDate() + 1)) {

        if (!workWeekends && isWeekend(cur)) continue;

        const sDate = new Date(cur.getFullYear(), cur.getMonth(), cur.getDate());
        shifts.push({ sDate, fDate: sDate });
      }
    }

    if (!shifts.length) {
      throw new Error("No working days in the selected range (check weekends setting and dates).");
    }

    // Next assignment code
    const assCode = assignments_nextAssignmentCode_();

    // Employees (lead optional; no duplicates)
    const empList = [];
    const seen = new Set();

    const leadCode = String(leadEmpCode || "").trim();
    const leadName = String(leadEmpName || "").trim();

    if (leadCode) {
      empList.push({ code: leadCode, name: leadName || leadCode, isLead: true });
      seen.add(leadCode);
    }

    for (let i = 0; i < otherEmpCodes.length; i++) {
      const c = String(otherEmpCodes[i] || "").trim();
      if (!c || seen.has(c)) continue;
      seen.add(c);
      empList.push({ code: c, name: otherEmpNames[i] || c, isLead: false });
    }

    if (!empList.length) throw new Error("No employees selected.");

    // Format DD/MM/YYYY for Assignments writer
    const tz = Session.getScriptTimeZone();
    const fmtDMY = (d) => Utilities.formatDate(d, tz, "dd/MM/yyyy");

    // Build items (one row per shift per employee)
    const items = [];
    for (let i = 0; i < shifts.length; i++) {
      const dayNum = String(i + 1);

      const stDmy = fmtDMY(shifts[i].sDate);
      const fiDmy = fmtDMY(shifts[i].fDate);

      for (const emp of empList) {
        items.push({
          ass_assCode: assCode,
          ass_active: true,
          ass_assDay: dayNum,
          ass_empCode: emp.code,
          ass_leadEmp: emp.isLead,

          ass_stDate: stDmy,
          ass_stTime: startTime,
          ass_fiDate: fiDmy,
          ass_fiTime: finishTime,

          ass_assType: assType,
          ass_courseType: (assType === 'Training Course') ? (courseType || 'NA') : '',
          ass_workDesc: workDesc,
          ass_shiftType: shiftType,

          ass_clientName: clientName,
          ass_clientID: clientIDStored,
          ass_projName: projectName,
          ass_projID: projIDStored,
          ass_projAddress: projectAddress,
          ass_projPostcode: projectPostcode,
          ass_sageID: projectSageId,

          ass_clientContNamePrimary: primaryContactName,
          ass_clientContIDPrimary: primaryIDStored,

          ass_clientContMobilePrimary: primaryContactMobile,
          ass_clientContNamesSecondary: secondaryNames,
          ass_clientContIDsSecondary: secondaryIDsStored,
          ass_clientContMobilesSecondary: secondaryMobiles,

          ass_parkType: parkType,
          ass_parkDesc: parkDesc,

          ass_ramsCodes: ramsCodes,
          ass_drsCodes: []
        });
      }
    }

    const res = submitNewAssignmentsData({
      token: payload.token,
      type: "newRow",
      items
    });

    if (res && res.error) throw new Error(res.error);

    return { ok: true, assCode };
  } catch (err) {
    return { error: err.message };
  }
}

// ===================================================================
// 7) Spare Block
// ===================================================================


// ===================================================================
// 8) Calendar Helper
// ===================================================================

function assignments_getCalendarRange(payload) {
  try {
    if (!payload || !payload.token || !validateToken(payload.token)) return { error: "Invalid session" };

    const session = initUserSessionPage(payload.token);
    if (!session || session.error) return { error: session?.error || "Session error" };

    const perms = session.permissions || {};

    // ✅ Correct permission keys:
    // - assignments: view assignments
    // - editAssignments: edit/cancel assignments

    const canView = (perms.assignments === true);
    if (!canView) return { error: "NO_PERMISSION" };

    const startYmd = String(payload.startYmd || "").trim();
    const endYmd   = String(payload.endYmd || "").trim();

    const requestedCols = [
      // identity + grouping
      "ass_assCode",
      "ass_active",
      "ass_assDay",

      // employee
      "ass_empCode",
      "ass_empName",
      "ass_empMobile",
      "ass_leadEmp",

      // timing
      "ass_shiftType",
      "ass_stDate",
      "ass_stTime",
      "ass_fiDate",
      "ass_fiTime",

      // assignment info
      "ass_assType",
      "ass_workDesc",

      // client/project
      "ass_clientName",
      "ass_projName",
      "ass_projAddress",
      "ass_projPostcode",
      "ass_projID",

      // contacts
      "ass_clientContNamePrimary",
      "ass_clientContMobilePrimary",
      "ass_clientContNamesSecondary",
      "ass_clientContMobilesSecondary",
      "ass_clientContIDPrimary",
      "ass_clientContIDsSecondary",

      // parking
      "ass_parkType",
      "ass_parkDesc",

      // docs/codes
      "ass_ramsCodes",
      "ass_drsCodes",

      "ass_courseType"
    ];


    const rows = getAssignmentsData(
      requestedCols,
      { activeOnly: true, dateRange: { startYmd, endYmd } },
      { dateFormat: "ymd" }
    );

    return { ok: true, rows };
  } catch (err) {
    return { error: err.message };
  }
}

function _zipAligned_(idsArr, namesArr, mobsArr){
  const ids = Array.isArray(idsArr) ? idsArr.map(x => String(x ?? "").trim()) : [];
  const names = Array.isArray(namesArr) ? namesArr.map(x => String(x ?? "").trim()) : [];
  const mobs = Array.isArray(mobsArr) ? mobsArr.map(x => String(x ?? "").trim()) : [];

  const n = Math.max(ids.length, names.length, mobs.length);
  const out = [];

  for (let i = 0; i < n; i++){
    const id = String(ids[i] ?? "").trim();
    const name = String(names[i] ?? "").trim();
    let mob = String(mobs[i] ?? "").trim();

    if (!mob) mob = "NA";

    // Keep only coherent entries (must have id + name)
    if (!id || !name) continue;

    out.push({ id, name, mobile: mob });
  }

  return out;
}

function _dedupeByIdPreserveOrder_(pairs){
  const out = [];
  const seen = new Set();
  (pairs || []).forEach(p => {
    const id = String(p?.id ?? "").trim();
    const name = String(p?.name ?? "").trim();
    let mob = String(p?.mobile ?? "").trim();
    if (!mob) mob = "NA";

    if (!id || !name) return;
    if (seen.has(id)) return;
    seen.add(id);
    out.push({ id, name, mobile: mob });
  });
  return out;
}

function _pairsToArrays_(pairs){
  const ids = [];
  const names = [];
  const mobiles = [];

  (pairs || []).forEach(p => {
    ids.push(String(p.id ?? "").trim());
    names.push(String(p.name ?? "").trim());
    mobiles.push(String(p.mobile ?? "").trim() || "NA");
  });

  return { ids, names, mobiles };
}

function _buildPeopleMapByIdFromCapsule_(projectId){
  const pid = String(projectId || "").trim();
  if (!pid) return new Map();

  const people = capsule_getProjectPeople(pid) || [];
  const map = new Map();

  people.forEach(p => {
    const id = String(p?.id ?? "").trim();
    const name = String(p?.name ?? "").trim();

    // keep alignment placeholders like you do elsewhere
    let mobile = String(p?.mobile ?? "").trim();
    if (!mobile) mobile = "NA";

    if (!id || !name) return;
    map.set(id, { id, name, mobile });
  });

  return map;
}

/**
 * Get all rows for assCode (include inactive), and return:
 *  - projectId (ass_projID) from first row
 *  - rows (objects) including day+emp+contact fields needed for edits
 */
function _getAssignmentRowsForContacts_(assCode){
  const requestedCols = [
    "ass_assCode",
    "ass_assDay",
    "ass_empCode",
    "ass_active",

    // project id for Capsule lookup
    "ass_projID",

    // primary
    "ass_clientContIDPrimary",
    "ass_clientContNamePrimary",
    "ass_clientContMobilePrimary",

    // secondary arrays
    "ass_clientContIDsSecondary",
    "ass_clientContNamesSecondary",
    "ass_clientContMobilesSecondary"
  ];

  const rows = getAssignmentsData(requestedCols, { ass_assCode: assCode }, { dateFormat: "dmy" }) || [];
  const projectId = rows.length ? String(rows[0].ass_projID || "").trim() : "";

  return { rows, projectId };
}

function _filterTargetsByScope_(rows, assDayOrBlank){
  const dayKey = String(assDayOrBlank || "").trim();
  if (!dayKey) return rows;

  return rows.filter(r => String(r.ass_assDay || "").trim() === dayKey);
}

function _buildBatchEditItemsForTargets_(targets, patchBuilder){
  // patchBuilder(row) => object of fields to set (excluding keys)
  const items = [];

  targets.forEach(r => {
    const assDay = String(r.ass_assDay || "").trim();
    const empCode = String(r.ass_empCode || "").trim();
    if (!assDay || !empCode) return;

    const patch = patchBuilder(r);
    if (!patch || typeof patch !== "object") return;

    // must include composite key
    items.push(Object.assign({
      ass_assCode: String(r.ass_assCode || "").trim(),
      ass_assDay: assDay,
      ass_empCode: empCode
    }, patch));
  });

  return items;
}


// ===================================================================
// 9) SPARE
// ===================================================================


// ===================================================================
// 10) Micro Edit Assignment (NEW)
//     Explicit micro-actions only (no legacy 4-mode bulk logic)
//
//     Supported modes:
//       - remove_day : Remove ONE person from ONE day
//       - remove_all : Remove ONE person from ALL days
//       - add_day    : Add Specific Person(s) to ONE day (reactivate if existed)
//       - add_all    : Add Specific Person(s) to ALL days (reactivate if existed)
//       - lead_day   : Change Lead for ONE day
//       - lead_all   : Change Lead for ALL days
// ===================================================================

function assignments_saveEditAssignment(payload) {
  try {
    // ---- session / permission gate ----
    if (!payload || !payload.token || !validateToken(payload.token)) throw new Error("Invalid session");
    if (!getManagerNameByToken(payload.token)) throw new Error("Invalid session");

    const session = initUserSessionPage(payload.token);
    if (!session || session.error) throw new Error("Session error");

    const perms = session.permissions || {};
    if (!perms.editAssignments) throw new Error("NO_PERMISSION");

    // ---- params ----
    const mode = String(payload.mode || "").trim().toLowerCase();
    const assCode = String(payload.assCode || "").trim();
    const assDay  = String(payload.assDay  || "").trim();

    if (!assCode) throw new Error("Missing assCode");

    const MODES = new Set([
      "remove_day", "remove_all",
      "cancel_group_day", "cancel_group_all",
      "add_day", "add_all",
      "lead_day", "lead_all",

      // ✅ Contacts
      "contact_primary_day",
      "contact_primary_all",
      "contact_secondary_add_day",
      "contact_secondary_add_all",
      "contact_secondary_remove_day",
      "contact_secondary_remove_all",
      
      // ✅ Work Description
      "workdesc_group_day",
      "workdesc_group_all",
      "workdesc_emp_day",
      "workdesc_emp_all",

      // ✅ Times
      "time_day",
      "time_all"
    ]);

    if (!MODES.has(mode)) throw new Error("Invalid mode");

    // ---- route ----
    if (mode === "remove_day") {
      const empCode = String(payload.empCode || "").trim();
      if (!assDay || !empCode) throw new Error("Missing assDay or empCode");
      return assignments_removePersonFromDay_({ token: payload.token, assCode, assDay, empCode });
    }

    if (mode === "remove_all") {
      const empCode = String(payload.empCode || "").trim();
      if (!empCode) throw new Error("Missing empCode");
      return assignments_removePersonFromAllDays_({ token: payload.token, assCode, empCode });
    }

    if (mode === "cancel_group_day") {
      if (!assDay) throw new Error("Missing assDay");
      return assignments_cancelGroupForDay_({ token: payload.token, assCode, assDay });
    }

    if (mode === "cancel_group_all") {
      return assignments_cancelGroupForAllDays_({ token: payload.token, assCode });
    }    

    if (mode === "add_day") {
      const addEmpCodes = Array.isArray(payload.addEmpCodes)
        ? payload.addEmpCodes.map(x => String(x).trim()).filter(Boolean)
        : [];
      if (!assDay || !addEmpCodes.length) return { ok: true };
      return assignments_addEmployeesToGroupDay_({ token: payload.token, assCode, assDay, addEmpCodes });
    }

    if (mode === "add_all") {
      const addEmpCodes = Array.isArray(payload.addEmpCodes)
        ? payload.addEmpCodes.map(x => String(x).trim()).filter(Boolean)
        : [];
      if (!addEmpCodes.length) return { ok: true };
      return assignments_addEmployeesToGroup_({ token: payload.token, assCode, addEmpCodes });
    }

    if (mode === "lead_day") {
      const leadEmpCode = String(payload.leadEmpCode || "").trim();
      if (!assDay || !leadEmpCode) throw new Error("Missing assDay or leadEmpCode");
      return assignments_setLeadForDay_({ token: payload.token, assCode, assDay, leadEmpCode });
    }

    if (mode === "lead_all") {
      const leadEmpCode = String(payload.leadEmpCode || "").trim();
      if (!leadEmpCode) throw new Error("Missing leadEmpCode");
      return assignments_setLeadForAllDays_({ token: payload.token, assCode, leadEmpCode });
    }

    if (mode === "contact_primary_day") {
      const contactId = String(payload.contactId || "").trim();
      if (!assDay || !contactId) throw new Error("Missing assDay or contactId");
      return assignments_setPrimaryContactForDay_({ token: payload.token, assCode, assDay, contactId });
    }

    if (mode === "contact_primary_all") {
      const contactId = String(payload.contactId || "").trim();
      if (!contactId) throw new Error("Missing contactId");
      return assignments_setPrimaryContactForAllDays_({ token: payload.token, assCode, contactId });
    }

    if (mode === "contact_secondary_add_day") {
      const contactIds = Array.isArray(payload.contactIds)
        ? payload.contactIds.map(x => String(x).trim()).filter(Boolean)
        : [];
      if (!assDay) throw new Error("Missing assDay");
      if (!contactIds.length) return { ok: true };
      return assignments_addSecondaryContactsForDay_({ token: payload.token, assCode, assDay, contactIds });
    }

    if (mode === "contact_secondary_add_all") {
      const contactIds = Array.isArray(payload.contactIds)
        ? payload.contactIds.map(x => String(x).trim()).filter(Boolean)
        : [];
      if (!contactIds.length) return { ok: true };
      return assignments_addSecondaryContactsForAllDays_({ token: payload.token, assCode, contactIds });
    }

    if (mode === "contact_secondary_remove_day") {
      const removeId = String(payload.removeId || "").trim();
      if (!assDay || !removeId) throw new Error("Missing assDay or removeId");
      return assignments_removeSecondaryContactForDay_({ token: payload.token, assCode, assDay, removeId });
    }

    if (mode === "contact_secondary_remove_all") {
      const removeId = String(payload.removeId || "").trim();
      if (!removeId) throw new Error("Missing removeId");
      return assignments_removeSecondaryContactForAllDays_({ token: payload.token, assCode, removeId });
    }

    if (mode === "workdesc_group_day") {
      const workDesc = (payload.workDesc != null) ? String(payload.workDesc) : "";
      if (!assDay) throw new Error("Missing assDay");
      return assignments_setWorkDescForGroupDay_({
        token: payload.token,
        assCode,
        assDay,
        workDesc
      });
    }

    if (mode === "workdesc_group_all") {
      const workDesc = (payload.workDesc != null) ? String(payload.workDesc) : "";
      return assignments_setWorkDescForGroupAllDays_({
        token: payload.token,
        assCode,
        workDesc
      });
    }

    if (mode === "workdesc_emp_day") {
      const empCode = String(payload.empCode || "").trim();
      const workDesc = (payload.workDesc != null) ? String(payload.workDesc) : "";
      if (!assDay || !empCode) throw new Error("Missing assDay or empCode");
      return assignments_setWorkDescForEmpDay_({
        token: payload.token,
        assCode,
        assDay,
        empCode,
        workDesc
      });
    }

    if (mode === "workdesc_emp_all") {
      const empCode = String(payload.empCode || "").trim();
      const workDesc = (payload.workDesc != null) ? String(payload.workDesc) : "";
      if (!empCode) throw new Error("Missing empCode");
      return assignments_setWorkDescForEmpAllDays_({
        token: payload.token,
        assCode,
        empCode,
        workDesc
      });
    }

    if (mode === "time_day") {
      const empCode = String(payload.empCode || "").trim();
      const startTime = (payload.startTime != null) ? String(payload.startTime).trim() : "";
      const finishTime = (payload.finishTime != null) ? String(payload.finishTime).trim() : "";
      if (!assDay || !empCode) throw new Error("Missing assDay or empCode");
      return assignments_setTimesForEmpDay_({
        token: payload.token,
        assCode,
        assDay,
        empCode,
        startTime,
        finishTime
      });
    }

    if (mode === "time_all") {
      const empCode = String(payload.empCode || "").trim();
      const startTime = (payload.startTime != null) ? String(payload.startTime).trim() : "";
      const finishTime = (payload.finishTime != null) ? String(payload.finishTime).trim() : "";
      if (!empCode) throw new Error("Missing empCode");
      return assignments_setTimesForEmpAllDays_({
        token: payload.token,
        assCode,
        empCode,
        startTime,
        finishTime
      });
    }

    return { ok: true };
  } catch (err) {
    return { error: err.message };
  }
}


// ===================================================================
// 10a) Micro: remove ONE person from ONE day
//      - sets Active=false
//      - also clears Lead flag (good hygiene)
// ===================================================================

function assignments_removePersonFromDay_(payload) {
  try {
    if (!payload || !payload.token || !validateToken(payload.token)) throw new Error("Invalid session");
    if (!getManagerNameByToken(payload.token)) throw new Error("Invalid session");

    const session = initUserSessionPage(payload.token);
    if (!session || session.error) throw new Error("Session error");

    const perms = session.permissions || {};
    if (!perms.editAssignments) throw new Error("NO_PERMISSION");

    const assCode = String(payload.assCode || "").trim();
    const assDay  = String(payload.assDay  || "").trim();
    const empCode = String(payload.empCode || "").trim();
    if (!assCode || !assDay || !empCode) throw new Error("Missing assCode/assDay/empCode");

    const res = submitNewAssignmentsData({
      token: payload.token,
      type: "batchEdit",
      items: [{
        ass_assCode: assCode,
        ass_assDay: assDay,
        ass_empCode: empCode,
        ass_active: false,
        ass_leadEmp: false
      }]
    });

    if (res && res.error) throw new Error(res.error);
    return { ok: true };
  } catch (err) {
    return { error: err.message };
  }
}


// ===================================================================
// 10b) Micro: remove ONE person from ALL days
//      - sets Active=false for all rows matching assCode+empCode
//      - also clears Lead flag on those rows
// ===================================================================

function assignments_removePersonFromAllDays_(payload) {
  try {
    if (!payload || !payload.token || !validateToken(payload.token)) throw new Error("Invalid session");
    if (!getManagerNameByToken(payload.token)) throw new Error("Invalid session");

    const session = initUserSessionPage(payload.token);
    if (!session || session.error) throw new Error("Session error");

    const perms = session.permissions || {};
    if (!perms.editAssignments) throw new Error("NO_PERMISSION");

    const assCode = String(payload.assCode || "").trim();
    const empCode = String(payload.empCode || "").trim();
    if (!assCode || !empCode) throw new Error("Missing assCode/empCode");

    // Pull rows for this assCode (include inactive)
    const requestedCols = ["ass_assCode","ass_assDay","ass_empCode","ass_active","ass_leadEmp"];
    const rows = getAssignmentsData(requestedCols, { ass_assCode: assCode }, { dateFormat: "dmy" }) || [];
    if (!rows.length) return { ok: true };

    const targets = rows.filter(r => String(r.ass_empCode || "").trim() === empCode);
    if (!targets.length) return { ok: true };

    const items = targets.map(r => ({
      ass_assCode: assCode,
      ass_assDay:  String(r.ass_assDay || "").trim(),
      ass_empCode: empCode,
      ass_active: false,
      ass_leadEmp: false
    }));

    const res = submitNewAssignmentsData({
      token: payload.token,
      type: "batchEdit",
      items
    });

    if (res && res.error) throw new Error(res.error);
    return { ok: true };
  } catch (err) {
    return { error: err.message };
  }
}


// ===================================================================
// 10c) Micro: set Lead for ONE day
//      - ensures exactly one lead on that day
//      - if chosen lead row is inactive, reactivates it (a lead must be active)
//      - preserves other rows' active status
// ===================================================================

function assignments_setLeadForDay_(payload) {
  try {
    if (!payload || !payload.token || !validateToken(payload.token)) throw new Error("Invalid session");
    if (!getManagerNameByToken(payload.token)) throw new Error("Invalid session");

    const session = initUserSessionPage(payload.token);
    if (!session || session.error) throw new Error("Session error");

    const perms = session.permissions || {};
    if (!perms.editAssignments) throw new Error("NO_PERMISSION");

    const assCode = String(payload.assCode || "").trim();
    const assDay  = String(payload.assDay  || "").trim();
    const leadEmpCode = String(payload.leadEmpCode || "").trim();

    if (!assCode || !assDay || !leadEmpCode) throw new Error("Missing assCode/assDay/leadEmpCode");

    const requestedCols = [
      "ass_assCode","ass_assDay","ass_empCode","ass_active","ass_leadEmp",

      // timing (needed for new lead row if missing)
      "ass_stDate","ass_stTime","ass_fiDate","ass_fiTime","ass_shiftType",

      // assignment details
      "ass_assType","ass_courseType","ass_workDesc",
      "ass_clientName","ass_clientID",
      "ass_projName","ass_projID","ass_projAddress","ass_projPostcode","ass_sageID",

      // contacts
      "ass_clientContNamePrimary","ass_clientContMobilePrimary","ass_clientContIDPrimary",
      "ass_clientContNamesSecondary","ass_clientContMobilesSecondary","ass_clientContIDsSecondary",

      // parking + docs
      "ass_parkType","ass_parkDesc",
      "ass_ramsCodes","ass_drsCodes"
    ];

    const rows = getAssignmentsData(requestedCols, { ass_assCode: assCode }, { dateFormat: "dmy" }) || [];
    if (!rows.length) return { ok: true };

    const dayRows = rows.filter(r => String(r.ass_assDay || "").trim() === assDay);
    if (!dayRows.length) throw new Error("No rows found for that day");

    // Template for that day (prefer current lead row)
    const template = dayRows.find(r => r.ass_leadEmp === true) || dayRows[0];

    const hasLeadRowAlready = dayRows.some(r => String(r.ass_empCode || "").trim() === leadEmpCode);

    const items = [];

    // Update all existing rows on that day: exactly one lead
    dayRows.forEach(r => {
      const rEmp = String(r.ass_empCode || "").trim();
      const isLead = (rEmp === leadEmpCode);

      const patch = {
        ass_assCode: assCode,
        ass_assDay: assDay,
        ass_empCode: rEmp,
        ass_leadEmp: isLead,
        ass_active: (r.ass_active === true)
      };

      // Ensure the chosen lead is active
      if (isLead && r.ass_active !== true) patch.ass_active = true;

      items.push(patch);
    });

    // If the chosen lead is NOT already on this day, add them (as lead)
    if (!hasLeadRowAlready) {
      items.push({
        ass_assCode: assCode,
        ass_active: true,
        ass_assDay: assDay,
        ass_empCode: leadEmpCode,
        ass_leadEmp: true,

        ass_stDate: template.ass_stDate,
        ass_stTime: template.ass_stTime,
        ass_fiDate: template.ass_fiDate,
        ass_fiTime: template.ass_fiTime,
        ass_shiftType: template.ass_shiftType,

        ass_assType: template.ass_assType,
        ass_courseType: template.ass_courseType,
        ass_workDesc: template.ass_workDesc,

        ass_clientName: template.ass_clientName,
        ass_clientID: template.ass_clientID,
        ass_projName: template.ass_projName,
        ass_projID: template.ass_projID,
        ass_projAddress: template.ass_projAddress,
        ass_projPostcode: template.ass_projPostcode,
        ass_sageID: template.ass_sageID,

        ass_clientContNamePrimary: template.ass_clientContNamePrimary,
        ass_clientContMobilePrimary: template.ass_clientContMobilePrimary,
        ass_clientContIDPrimary: template.ass_clientContIDPrimary,

        ass_clientContNamesSecondary: template.ass_clientContNamesSecondary,
        ass_clientContMobilesSecondary: template.ass_clientContMobilesSecondary,
        ass_clientContIDsSecondary: template.ass_clientContIDsSecondary,

        ass_parkType: template.ass_parkType,
        ass_parkDesc: template.ass_parkDesc,

        ass_ramsCodes: template.ass_ramsCodes,
        ass_drsCodes: template.ass_drsCodes
      });
    }

    const res = submitNewAssignmentsData({
      token: payload.token,
      type: "upsertRows",
      items
    });

    if (res && res.error) throw new Error(res.error);
    return { ok: true, addedLeadRow: !hasLeadRowAlready };
  } catch (err) {
    return { error: err.message };
  }
}


// ===================================================================
// 10d) Micro: set Lead for ALL days
//      - repeats lead enforcement per day
//      - if chosen employee does not exist on every day, add new rows as necessary
//      - if chosen lead row is inactive for some day, reactivates it
// ===================================================================

function assignments_setLeadForAllDays_(payload) {
  try {
    if (!payload || !payload.token || !validateToken(payload.token)) throw new Error("Invalid session");
    if (!getManagerNameByToken(payload.token)) throw new Error("Invalid session");

    const session = initUserSessionPage(payload.token);
    if (!session || session.error) throw new Error("Session error");

    const perms = session.permissions || {};
    if (!perms.editAssignments) throw new Error("NO_PERMISSION");

    const assCode = String(payload.assCode || "").trim();
    const leadEmpCode = String(payload.leadEmpCode || "").trim();
    if (!assCode || !leadEmpCode) throw new Error("Missing assCode/leadEmpCode");

    const requestedCols = [
      "ass_assCode","ass_assDay","ass_empCode","ass_active","ass_leadEmp",

      // timing (needed for new lead rows if missing)
      "ass_stDate","ass_stTime","ass_fiDate","ass_fiTime","ass_shiftType",

      // assignment details
      "ass_assType","ass_courseType","ass_workDesc",
      "ass_clientName","ass_clientID",
      "ass_projName","ass_projID","ass_projAddress","ass_projPostcode","ass_sageID",

      // contacts
      "ass_clientContNamePrimary","ass_clientContMobilePrimary","ass_clientContIDPrimary",
      "ass_clientContNamesSecondary","ass_clientContMobilesSecondary","ass_clientContIDsSecondary",

      // parking + docs
      "ass_parkType","ass_parkDesc",
      "ass_ramsCodes","ass_drsCodes"
    ];

    const rows = getAssignmentsData(requestedCols, { ass_assCode: assCode }, { dateFormat: "dmy" }) || [];
    if (!rows.length) return { ok: true };

    const days = Array.from(new Set(rows.map(r => String(r.ass_assDay || "").trim()).filter(Boolean)))
      .sort((a,b) => {
        const na = /^\d+$/.test(a) ? Number(a) : null;
        const nb = /^\d+$/.test(b) ? Number(b) : null;
        if (na != null && nb != null) return na - nb;
        return String(a).localeCompare(String(b));
      });

    const items = [];

    days.forEach(day => {
      const dayRows = rows.filter(r => String(r.ass_assDay || "").trim() === day);
      if (!dayRows.length) return;

      const template = dayRows.find(r => r.ass_leadEmp === true) || dayRows[0];
      const hasLeadRow = dayRows.some(r => String(r.ass_empCode || "").trim() === leadEmpCode);

      // Update all existing rows for that day
      dayRows.forEach(r => {
        const rEmp = String(r.ass_empCode || "").trim();
        const isLead = (rEmp === leadEmpCode);

        const patch = {
          ass_assCode: assCode,
          ass_assDay: day,
          ass_empCode: rEmp,
          ass_leadEmp: isLead,
          ass_active: (r.ass_active === true)
        };

        if (isLead && r.ass_active !== true) patch.ass_active = true;

        items.push(patch);
      });

      // If missing on this day, add chosen lead as a NEW row (lead=true)
      if (!hasLeadRow) {
        items.push({
          ass_assCode: assCode,
          ass_active: true,
          ass_assDay: day,
          ass_empCode: leadEmpCode,
          ass_leadEmp: true,

          ass_stDate: template.ass_stDate,
          ass_stTime: template.ass_stTime,
          ass_fiDate: template.ass_fiDate,
          ass_fiTime: template.ass_fiTime,
          ass_shiftType: template.ass_shiftType,

          ass_assType: template.ass_assType,
          ass_courseType: template.ass_courseType,
          ass_workDesc: template.ass_workDesc,

          ass_clientName: template.ass_clientName,
          ass_clientID: template.ass_clientID,
          ass_projName: template.ass_projName,
          ass_projID: template.ass_projID,
          ass_projAddress: template.ass_projAddress,
          ass_projPostcode: template.ass_projPostcode,
          ass_sageID: template.ass_sageID,

          ass_clientContNamePrimary: template.ass_clientContNamePrimary,
          ass_clientContMobilePrimary: template.ass_clientContMobilePrimary,
          ass_clientContIDPrimary: template.ass_clientContIDPrimary,

          ass_clientContNamesSecondary: template.ass_clientContNamesSecondary,
          ass_clientContMobilesSecondary: template.ass_clientContMobilesSecondary,
          ass_clientContIDsSecondary: template.ass_clientContIDsSecondary,

          ass_parkType: template.ass_parkType,
          ass_parkDesc: template.ass_parkDesc,

          ass_ramsCodes: template.ass_ramsCodes,
          ass_drsCodes: template.ass_drsCodes
        });
      }
    });

    if (!items.length) return { ok: true };

    const res = submitNewAssignmentsData({
      token: payload.token,
      type: "upsertRows",
      items
    });

    if (res && res.error) throw new Error(res.error);

    return { ok: true };
  } catch (err) {
    return { error: err.message };
  }
}

// ===================================================================
// 10e) Micro: Set primary contact (day)
// ===================================================================
function assignments_setPrimaryContactForDay_(payload){
  try {
    if (!payload || !payload.token || !validateToken(payload.token)) throw new Error("Invalid session");
    if (!getManagerNameByToken(payload.token)) throw new Error("Invalid session");

    const session = initUserSessionPage(payload.token);
    if (!session || session.error) throw new Error("Session error");

    const perms = session.permissions || {};
    if (!perms.editAssignments) throw new Error("NO_PERMISSION");

    const assCode   = String(payload.assCode || "").trim();
    const assDay    = String(payload.assDay  || "").trim();
    const contactId = String(payload.contactId || "").trim();

    if (!assCode || !assDay || !contactId) throw new Error("Missing assCode/assDay/contactId");

    const { rows, projectId } = _getAssignmentRowsForContacts_(assCode);
    if (!rows.length) return { ok: true };
    if (!projectId) throw new Error("Missing Project ID on assignment rows (ass_projID) - cannot lookup Capsule contacts.");

    const peopleMap = _buildPeopleMapByIdFromCapsule_(projectId);
    if (!peopleMap.has(contactId)) {
      throw new Error("Selected contact not found in Capsule people list for this project.");
    }

    const person = peopleMap.get(contactId);

    const targets = _filterTargetsByScope_(rows, assDay);
    if (!targets.length) return { ok: true };

    const items = _buildBatchEditItemsForTargets_(targets, (r) => {
      const pairs = _zipAligned_(
        r.ass_clientContIDsSecondary,
        r.ass_clientContNamesSecondary,
        r.ass_clientContMobilesSecondary
      );

      // remove new primary from secondary (by ID)
      const kept = pairs.filter(p => String(p.id || "").trim() !== String(person.id || "").trim());
      const out = _pairsToArrays_(kept);

      return {
        ass_clientContIDPrimary: person.id,
        ass_clientContNamePrimary: person.name,
        ass_clientContMobilePrimary: person.mobile,

        // ✅ ensure primary cannot also be secondary
        ass_clientContIDsSecondary: out.ids,
        ass_clientContNamesSecondary: out.names,
        ass_clientContMobilesSecondary: out.mobiles
      };
    });

    if (!items.length) return { ok: true };

    const res = submitNewAssignmentsData({
      token: payload.token,
      type: "batchEdit",
      items
    });

    if (res && res.error) throw new Error(res.error);
    return { ok: true };

  } catch (err) {
    return { error: err.message };
  }
}


// ===================================================================
// 10f) Micro: Set primary contact (all days)
// ===================================================================
function assignments_setPrimaryContactForAllDays_(payload){
  try {
    if (!payload || !payload.token || !validateToken(payload.token)) throw new Error("Invalid session");
    if (!getManagerNameByToken(payload.token)) throw new Error("Invalid session");

    const session = initUserSessionPage(payload.token);
    if (!session || session.error) throw new Error("Session error");

    const perms = session.permissions || {};
    if (!perms.editAssignments) throw new Error("NO_PERMISSION");

    const assCode   = String(payload.assCode || "").trim();
    const contactId = String(payload.contactId || "").trim();

    if (!assCode || !contactId) throw new Error("Missing assCode/contactId");

    const { rows, projectId } = _getAssignmentRowsForContacts_(assCode);
    if (!rows.length) return { ok: true };
    if (!projectId) throw new Error("Missing Project ID on assignment rows (ass_projID) - cannot lookup Capsule contacts.");

    const peopleMap = _buildPeopleMapByIdFromCapsule_(projectId);
    if (!peopleMap.has(contactId)) {
      throw new Error("Selected contact not found in Capsule people list for this project.");
    }

    const person = peopleMap.get(contactId);

    const items = _buildBatchEditItemsForTargets_(rows, (r) => {
      const pairs = _zipAligned_(
        r.ass_clientContIDsSecondary,
        r.ass_clientContNamesSecondary,
        r.ass_clientContMobilesSecondary
      );

      // remove new primary from secondary (by ID)
      const kept = pairs.filter(p => String(p.id || "").trim() !== String(person.id || "").trim());
      const out = _pairsToArrays_(kept);

      return {
        ass_clientContIDPrimary: person.id,
        ass_clientContNamePrimary: person.name,
        ass_clientContMobilePrimary: person.mobile,

        // ✅ ensure primary cannot also be secondary
        ass_clientContIDsSecondary: out.ids,
        ass_clientContNamesSecondary: out.names,
        ass_clientContMobilesSecondary: out.mobiles
      };
    });

    if (!items.length) return { ok: true };

    const res = submitNewAssignmentsData({
      token: payload.token,
      type: "batchEdit",
      items
    });

    if (res && res.error) throw new Error(res.error);
    return { ok: true };

  } catch (err) {
    return { error: err.message };
  }
}


// ===================================================================
// 10g) Add secondary contacts (day)
// ===================================================================
function assignments_addSecondaryContactsForDay_(payload){
  try {
    if (!payload || !payload.token || !validateToken(payload.token)) throw new Error("Invalid session");
    if (!getManagerNameByToken(payload.token)) throw new Error("Invalid session");

    const session = initUserSessionPage(payload.token);
    if (!session || session.error) throw new Error("Session error");

    const perms = session.permissions || {};
    if (!perms.editAssignments) throw new Error("NO_PERMISSION");

    const assCode = String(payload.assCode || "").trim();
    const assDay  = String(payload.assDay  || "").trim();
    const contactIds = Array.isArray(payload.contactIds)
      ? payload.contactIds.map(x => String(x).trim()).filter(Boolean)
      : [];

    if (!assCode || !assDay) throw new Error("Missing assCode/assDay");
    if (!contactIds.length) return { ok: true };

    const { rows, projectId } = _getAssignmentRowsForContacts_(assCode);
    if (!rows.length) return { ok: true };
    if (!projectId) throw new Error("Missing Project ID on assignment rows (ass_projID) - cannot lookup Capsule contacts.");

    const peopleMap = _buildPeopleMapByIdFromCapsule_(projectId);

    // Build add pairs from capsule map
    const addPairs = contactIds
      .filter(id => peopleMap.has(id))
      .map(id => peopleMap.get(id));

    if (!addPairs.length) return { ok: true };

    const targets = _filterTargetsByScope_(rows, assDay);
    if (!targets.length) return { ok: true };

    const items = _buildBatchEditItemsForTargets_(targets, (r) => {
      const curPairs = _zipAligned_(
        r.ass_clientContIDsSecondary,
        r.ass_clientContNamesSecondary,
        r.ass_clientContMobilesSecondary
      );

      const merged = _dedupeByIdPreserveOrder_(curPairs.concat(addPairs));
      const out = _pairsToArrays_(merged);

      return {
        ass_clientContIDsSecondary: out.ids,
        ass_clientContNamesSecondary: out.names,
        ass_clientContMobilesSecondary: out.mobiles
      };
    });

    if (!items.length) return { ok: true };

    const res = submitNewAssignmentsData({
      token: payload.token,
      type: "batchEdit",
      items
    });

    if (res && res.error) throw new Error(res.error);
    return { ok: true };
  } catch (err) {
    return { error: err.message };
  }
}



// ===================================================================
// 10h) Micro: Add secondary contacts (all days)
// ===================================================================
function assignments_addSecondaryContactsForAllDays_(payload){
  try {
    if (!payload || !payload.token || !validateToken(payload.token)) throw new Error("Invalid session");
    if (!getManagerNameByToken(payload.token)) throw new Error("Invalid session");

    const session = initUserSessionPage(payload.token);
    if (!session || session.error) throw new Error("Session error");

    const perms = session.permissions || {};
    if (!perms.editAssignments) throw new Error("NO_PERMISSION");

    const assCode = String(payload.assCode || "").trim();
    const contactIds = Array.isArray(payload.contactIds)
      ? payload.contactIds.map(x => String(x).trim()).filter(Boolean)
      : [];

    if (!assCode) throw new Error("Missing assCode");
    if (!contactIds.length) return { ok: true };

    const { rows, projectId } = _getAssignmentRowsForContacts_(assCode);
    if (!rows.length) return { ok: true };
    if (!projectId) throw new Error("Missing Project ID on assignment rows (ass_projID) - cannot lookup Capsule contacts.");

    const peopleMap = _buildPeopleMapByIdFromCapsule_(projectId);

    const addPairs = contactIds
      .filter(id => peopleMap.has(id))
      .map(id => peopleMap.get(id));

    if (!addPairs.length) return { ok: true };

    const items = _buildBatchEditItemsForTargets_(rows, (r) => {
      const curPairs = _zipAligned_(
        r.ass_clientContIDsSecondary,
        r.ass_clientContNamesSecondary,
        r.ass_clientContMobilesSecondary
      );

      const merged = _dedupeByIdPreserveOrder_(curPairs.concat(addPairs));
      const out = _pairsToArrays_(merged);

      return {
        ass_clientContIDsSecondary: out.ids,
        ass_clientContNamesSecondary: out.names,
        ass_clientContMobilesSecondary: out.mobiles
      };
    });

    if (!items.length) return { ok: true };

    const res = submitNewAssignmentsData({
      token: payload.token,
      type: "batchEdit",
      items
    });

    if (res && res.error) throw new Error(res.error);
    return { ok: true };
  } catch (err) {
    return { error: err.message };
  }
}


// ===================================================================
// 10i) Micro: Remove a secondary contact by NAME (day)
// ===================================================================
function assignments_removeSecondaryContactForDay_(payload){
  try {
    if (!payload || !payload.token || !validateToken(payload.token)) throw new Error("Invalid session");
    if (!getManagerNameByToken(payload.token)) throw new Error("Invalid session");

    const session = initUserSessionPage(payload.token);
    if (!session || session.error) throw new Error("Session error");

    const perms = session.permissions || {};
    if (!perms.editAssignments) throw new Error("NO_PERMISSION");

    const assCode = String(payload.assCode || "").trim();
    const assDay  = String(payload.assDay  || "").trim();
    const removeId = String(payload.removeId || "").trim();

    if (!assCode || !assDay || !removeId) throw new Error("Missing assCode/assDay/removeId");

    const { rows } = _getAssignmentRowsForContacts_(assCode);
    if (!rows.length) return { ok: true };

    const targets = _filterTargetsByScope_(rows, assDay);
    if (!targets.length) return { ok: true };

    const items = _buildBatchEditItemsForTargets_(targets, (r) => {
      const pairs = _zipAligned_(
        r.ass_clientContIDsSecondary,
        r.ass_clientContNamesSecondary,
        r.ass_clientContMobilesSecondary
      );

      const kept = pairs.filter(p => String(p.id || "").trim() !== removeId);
      const out = _pairsToArrays_(kept);

      return {
        ass_clientContIDsSecondary: out.ids,
        ass_clientContNamesSecondary: out.names,
        ass_clientContMobilesSecondary: out.mobiles
      };
    });

    if (!items.length) return { ok: true };

    const res = submitNewAssignmentsData({
      token: payload.token,
      type: "batchEdit",
      items
    });

    if (res && res.error) throw new Error(res.error);
    return { ok: true };
  } catch (err) {
    return { error: err.message };
  }
}


// ===================================================================
// 10j) Micro: Remove a secondary contact by NAME (all days)
// ===================================================================
function assignments_removeSecondaryContactForAllDays_(payload){
  try {
    if (!payload || !payload.token || !validateToken(payload.token)) throw new Error("Invalid session");
    if (!getManagerNameByToken(payload.token)) throw new Error("Invalid session");

    const session = initUserSessionPage(payload.token);
    if (!session || session.error) throw new Error("Session error");

    const perms = session.permissions || {};
    if (!perms.editAssignments) throw new Error("NO_PERMISSION");

    const assCode = String(payload.assCode || "").trim();
    const removeId = String(payload.removeId || "").trim();

    if (!assCode || !removeId) throw new Error("Missing assCode/removeId");

    const { rows } = _getAssignmentRowsForContacts_(assCode);
    if (!rows.length) return { ok: true };

    const items = _buildBatchEditItemsForTargets_(rows, (r) => {
      const pairs = _zipAligned_(
        r.ass_clientContIDsSecondary,
        r.ass_clientContNamesSecondary,
        r.ass_clientContMobilesSecondary
      );

      const kept = pairs.filter(p => String(p.id || "").trim() !== removeId);
      const out = _pairsToArrays_(kept);

      return {
        ass_clientContIDsSecondary: out.ids,
        ass_clientContNamesSecondary: out.names,
        ass_clientContMobilesSecondary: out.mobiles
      };
    });

    if (!items.length) return { ok: true };

    const res = submitNewAssignmentsData({
      token: payload.token,
      type: "batchEdit",
      items
    });

    if (res && res.error) throw new Error(res.error);
    return { ok: true };
  } catch (err) {
    return { error: err.message };
  }
}

// ===================================================================
// 10k) Micro: cancel GROUP for ONE day
//      - sets Active=false for all rows matching assCode + assDay
//      - clears Lead flag on those rows (hygiene)
// ===================================================================

function assignments_cancelGroupForDay_(payload) {
  try {
    if (!payload || !payload.token || !validateToken(payload.token)) throw new Error("Invalid session");
    if (!getManagerNameByToken(payload.token)) throw new Error("Invalid session");

    const session = initUserSessionPage(payload.token);
    if (!session || session.error) throw new Error("Session error");

    const perms = session.permissions || {};
    if (!perms.editAssignments) throw new Error("NO_PERMISSION");

    const assCode = String(payload.assCode || "").trim();
    const assDay  = String(payload.assDay  || "").trim();
    if (!assCode || !assDay) throw new Error("Missing assCode/assDay");

    // Pull rows for this assCode (include inactive)
    const requestedCols = ["ass_assCode","ass_assDay","ass_empCode","ass_active","ass_leadEmp"];
    const rows = getAssignmentsData(requestedCols, { ass_assCode: assCode }, { dateFormat: "dmy" }) || [];
    if (!rows.length) return { ok: true };

    const targets = rows.filter(r => String(r.ass_assDay || "").trim() === assDay);
    if (!targets.length) return { ok: true };

    const items = targets.map(r => ({
      ass_assCode: assCode,
      ass_assDay:  String(r.ass_assDay || "").trim(),
      ass_empCode: String(r.ass_empCode || "").trim(),
      ass_active: false,
      ass_leadEmp: false
    })).filter(it => it.ass_empCode); // safety

    if (!items.length) return { ok: true };

    const res = submitNewAssignmentsData({
      token: payload.token,
      type: "batchEdit",
      items
    });

    if (res && res.error) throw new Error(res.error);
    return { ok: true };
  } catch (err) {
    return { error: err.message };
  }
}


// ===================================================================
// 10l) Micro: cancel GROUP for ALL days
//      - sets Active=false for every row matching assCode
//      - clears Lead flag everywhere
// ===================================================================

function assignments_cancelGroupForAllDays_(payload) {
  try {
    if (!payload || !payload.token || !validateToken(payload.token)) throw new Error("Invalid session");
    if (!getManagerNameByToken(payload.token)) throw new Error("Invalid session");

    const session = initUserSessionPage(payload.token);
    if (!session || session.error) throw new Error("Session error");

    const perms = session.permissions || {};
    if (!perms.editAssignments) throw new Error("NO_PERMISSION");

    const assCode = String(payload.assCode || "").trim();
    if (!assCode) throw new Error("Missing assCode");

    const requestedCols = ["ass_assCode","ass_assDay","ass_empCode","ass_active","ass_leadEmp"];
    const rows = getAssignmentsData(requestedCols, { ass_assCode: assCode }, { dateFormat: "dmy" }) || [];
    if (!rows.length) return { ok: true };

    const items = rows.map(r => ({
      ass_assCode: assCode,
      ass_assDay:  String(r.ass_assDay || "").trim(),
      ass_empCode: String(r.ass_empCode || "").trim(),
      ass_active: false,
      ass_leadEmp: false
    })).filter(it => it.ass_assDay && it.ass_empCode);

    if (!items.length) return { ok: true };

    const res = submitNewAssignmentsData({
      token: payload.token,
      type: "batchEdit",
      items
    });

    if (res && res.error) throw new Error(res.error);
    return { ok: true };
  } catch (err) {
    return { error: err.message };
  }
}


// ===================================================================
// 10m) Micro: Edit Start/Finish times (INDIVIDUAL modal)
//      - time_day : one employee on one day
//      - time_all : one employee across all days
//
// Payload accepts startTime and/or finishTime (HH:MM). Either may be blank.
// Enforces: Night shift + same start/finish date cannot cross midnight
// ===================================================================

function _isValidHHMM_(s){
  const m = String(s || "").trim().match(/^(\d{1,2}):(\d{2})$/);
  if (!m) return false;
  const hh = Number(m[1]), mm = Number(m[2]);
  return Number.isFinite(hh) && Number.isFinite(mm) && hh >= 0 && hh <= 23 && mm >= 0 && mm <= 59;
}

function _timeToMins_(hhmm){
  const m = String(hhmm || "").trim().match(/^(\d{1,2}):(\d{2})$/);
  if (!m) return NaN;
  const hh = Number(m[1]), mm = Number(m[2]);
  if (hh < 0 || hh > 23 || mm < 0 || mm > 59) return NaN;
  return hh * 60 + mm;
}

function _isSameDmy_(d1, d2){
  const a = String(d1 || "").trim();
  const b = String(d2 || "").trim();
  return !!a && !!b && a === b;
}

function _validateNightSameDayNoMidnightCross_(row, startTimeMaybe, finishTimeMaybe){
  // Only applies when:
  // - shiftType === "Night"
  // - stDate === fiDate (same day)
  // - AND the resulting times would cross midnight (finish < start)
  const shiftType = String(row?.ass_shiftType || "").trim();
  if (shiftType !== "Night") return;

  if (!_isSameDmy_(row?.ass_stDate, row?.ass_fiDate)) return;

  // Determine "effective" times after edit (fall back to current row times)
  const effStart = startTimeMaybe ? String(startTimeMaybe).trim() : String(row?.ass_stTime || "").trim();
  const effFinish = finishTimeMaybe ? String(finishTimeMaybe).trim() : String(row?.ass_fiTime || "").trim();

  // If either missing, we can't evaluate crossing; allow (client should keep them valid)
  if (!effStart || !effFinish) return;
  if (!_isValidHHMM_(effStart) || !_isValidHHMM_(effFinish)) return;

  const stM = _timeToMins_(effStart);
  const fiM = _timeToMins_(effFinish);
  if (!Number.isFinite(stM) || !Number.isFinite(fiM)) return;

  if (fiM < stM) {
    throw new Error("Night shift with the same Start and Finish date cannot cross midnight. Please adjust times or dates.");
  }
}

function assignments_setTimesForEmpDay_(payload){
  try {
    if (!payload || !payload.token || !validateToken(payload.token)) throw new Error("Invalid session");
    if (!getManagerNameByToken(payload.token)) throw new Error("Invalid session");

    const session = initUserSessionPage(payload.token);
    if (!session || session.error) throw new Error("Session error");

    const perms = session.permissions || {};
    if (!perms.editAssignments) throw new Error("NO_PERMISSION");

    const assCode = String(payload.assCode || "").trim();
    const assDay  = String(payload.assDay  || "").trim();
    const empCode = String(payload.empCode || "").trim();
    const startTime  = String(payload.startTime || "").trim();
    const finishTime = String(payload.finishTime || "").trim();

    if (!assCode || !assDay || !empCode) throw new Error("Missing assCode/assDay/empCode");

    if (!startTime && !finishTime) return { ok: true }; // nothing to change

    if (startTime && !_isValidHHMM_(startTime)) throw new Error("Invalid startTime (expected HH:MM)");
    if (finishTime && !_isValidHHMM_(finishTime)) throw new Error("Invalid finishTime (expected HH:MM)");

    // Read the specific row (need shiftType + dates for the midnight rule)
    const requestedCols = [
      "ass_assCode","ass_assDay","ass_empCode",
      "ass_shiftType","ass_stDate","ass_fiDate",
      "ass_stTime","ass_fiTime"
    ];

    const rows = getAssignmentsData(requestedCols, { ass_assCode: assCode }, { dateFormat: "dmy" }) || [];
    if (!rows.length) return { ok: true };

    const target = rows.find(r =>
      String(r.ass_assDay || "").trim() === assDay &&
      String(r.ass_empCode || "").trim() === empCode
    );

    if (!target) throw new Error("No row found for that employee/day");

    _validateNightSameDayNoMidnightCross_(target, startTime, finishTime);

    const patch = {
      ass_assCode: assCode,
      ass_assDay: assDay,
      ass_empCode: empCode
    };
    if (startTime)  patch.ass_stTime = startTime;
    if (finishTime) patch.ass_fiTime = finishTime;

    const res = submitNewAssignmentsData({
      token: payload.token,
      type: "batchEdit",
      items: [patch]
    });

    if (res && res.error) throw new Error(res.error);
    return { ok: true };
  } catch (err) {
    return { error: err.message };
  }
}

function assignments_setTimesForEmpAllDays_(payload){
  try {
    if (!payload || !payload.token || !validateToken(payload.token)) throw new Error("Invalid session");
    if (!getManagerNameByToken(payload.token)) throw new Error("Invalid session");

    const session = initUserSessionPage(payload.token);
    if (!session || session.error) throw new Error("Session error");

    const perms = session.permissions || {};
    if (!perms.editAssignments) throw new Error("NO_PERMISSION");

    const assCode = String(payload.assCode || "").trim();
    const empCode = String(payload.empCode || "").trim();
    const startTime  = String(payload.startTime || "").trim();
    const finishTime = String(payload.finishTime || "").trim();

    if (!assCode || !empCode) throw new Error("Missing assCode/empCode");

    if (!startTime && !finishTime) return { ok: true }; // nothing to change

    if (startTime && !_isValidHHMM_(startTime)) throw new Error("Invalid startTime (expected HH:MM)");
    if (finishTime && !_isValidHHMM_(finishTime)) throw new Error("Invalid finishTime (expected HH:MM)");

    const requestedCols = [
      "ass_assCode","ass_assDay","ass_empCode",
      "ass_shiftType","ass_stDate","ass_fiDate",
      "ass_stTime","ass_fiTime"
    ];

    const rows = getAssignmentsData(requestedCols, { ass_assCode: assCode }, { dateFormat: "dmy" }) || [];
    if (!rows.length) return { ok: true };

    const targets = rows.filter(r => String(r.ass_empCode || "").trim() === empCode);
    if (!targets.length) return { ok: true };

    // Validate midnight rule per-row (because some days might be same-day, some might not)
    targets.forEach(r => _validateNightSameDayNoMidnightCross_(r, startTime, finishTime));

    const items = targets.map(r => {
      const day = String(r.ass_assDay || "").trim();
      const patch = {
        ass_assCode: assCode,
        ass_assDay: day,
        ass_empCode: empCode
      };
      if (startTime)  patch.ass_stTime = startTime;
      if (finishTime) patch.ass_fiTime = finishTime;
      return patch;
    }).filter(p => p.ass_assDay);

    if (!items.length) return { ok: true };

    const res = submitNewAssignmentsData({
      token: payload.token,
      type: "batchEdit",
      items
    });

    if (res && res.error) throw new Error(res.error);
    return { ok: true };
  } catch (err) {
    return { error: err.message };
  }
}

// ===================================================================
// 10n) Micro: Work Description edits
//
// Group modal:
//  - workdesc_group_day : updates ass_workDesc for ALL operatives on that day (including inactive)
//  - workdesc_group_all : updates ass_workDesc for ALL operatives on ALL days (including inactive)
//
// Individual modal:
//  - workdesc_emp_day   : updates ass_workDesc for ONE operative on ONE day
//  - workdesc_emp_all   : updates ass_workDesc for ONE operative across ALL days
// ===================================================================

function assignments_setWorkDescForGroupDay_(payload){
  try {
    if (!payload || !payload.token || !validateToken(payload.token)) throw new Error("Invalid session");
    if (!getManagerNameByToken(payload.token)) throw new Error("Invalid session");

    const session = initUserSessionPage(payload.token);
    if (!session || session.error) throw new Error("Session error");

    const perms = session.permissions || {};
    if (!perms.editAssignments) throw new Error("NO_PERMISSION");

    const assCode = String(payload.assCode || "").trim();
    const assDay  = String(payload.assDay  || "").trim();
    const workDesc = (payload.workDesc != null) ? String(payload.workDesc).trim() : "";

    if (!assCode || !assDay) throw new Error("Missing assCode/assDay");

    // Include inactive rows intentionally (do NOT use activeOnly)
    const requestedCols = ["ass_assCode","ass_assDay","ass_empCode"];
    const rows = getAssignmentsData(requestedCols, { ass_assCode: assCode }, { dateFormat: "dmy" }) || [];
    if (!rows.length) return { ok: true };

    const targets = rows.filter(r => String(r.ass_assDay || "").trim() === assDay);
    if (!targets.length) return { ok: true };

    const items = targets.map(r => ({
      ass_assCode: assCode,
      ass_assDay:  String(r.ass_assDay || "").trim(),
      ass_empCode: String(r.ass_empCode || "").trim(),
      ass_workDesc: workDesc
    })).filter(it => it.ass_assDay && it.ass_empCode);

    if (!items.length) return { ok: true };

    const res = submitNewAssignmentsData({
      token: payload.token,
      type: "batchEdit",
      items
    });

    if (res && res.error) throw new Error(res.error);
    return { ok: true };

  } catch (err) {
    return { error: err.message };
  }
}

function assignments_setWorkDescForGroupAllDays_(payload){
  try {
    if (!payload || !payload.token || !validateToken(payload.token)) throw new Error("Invalid session");
    if (!getManagerNameByToken(payload.token)) throw new Error("Invalid session");

    const session = initUserSessionPage(payload.token);
    if (!session || session.error) throw new Error("Session error");

    const perms = session.permissions || {};
    if (!perms.editAssignments) throw new Error("NO_PERMISSION");

    const assCode = String(payload.assCode || "").trim();
    const workDesc = (payload.workDesc != null) ? String(payload.workDesc).trim() : "";

    if (!assCode) throw new Error("Missing assCode");

    // Include inactive rows intentionally
    const requestedCols = ["ass_assCode","ass_assDay","ass_empCode"];
    const rows = getAssignmentsData(requestedCols, { ass_assCode: assCode }, { dateFormat: "dmy" }) || [];
    if (!rows.length) return { ok: true };

    const items = rows.map(r => ({
      ass_assCode: assCode,
      ass_assDay:  String(r.ass_assDay || "").trim(),
      ass_empCode: String(r.ass_empCode || "").trim(),
      ass_workDesc: workDesc
    })).filter(it => it.ass_assDay && it.ass_empCode);

    if (!items.length) return { ok: true };

    const res = submitNewAssignmentsData({
      token: payload.token,
      type: "batchEdit",
      items
    });

    if (res && res.error) throw new Error(res.error);
    return { ok: true };

  } catch (err) {
    return { error: err.message };
  }
}

function assignments_setWorkDescForEmpDay_(payload){
  try {
    if (!payload || !payload.token || !validateToken(payload.token)) throw new Error("Invalid session");
    if (!getManagerNameByToken(payload.token)) throw new Error("Invalid session");

    const session = initUserSessionPage(payload.token);
    if (!session || session.error) throw new Error("Session error");

    const perms = session.permissions || {};
    if (!perms.editAssignments) throw new Error("NO_PERMISSION");

    const assCode = String(payload.assCode || "").trim();
    const assDay  = String(payload.assDay  || "").trim();
    const empCode = String(payload.empCode || "").trim();
    const workDesc = (payload.workDesc != null) ? String(payload.workDesc).trim() : "";

    if (!assCode || !assDay || !empCode) throw new Error("Missing assCode/assDay/empCode");

    const requestedCols = ["ass_assCode","ass_assDay","ass_empCode"];
    const rows = getAssignmentsData(requestedCols, { ass_assCode: assCode }, { dateFormat: "dmy" }) || [];
    if (!rows.length) return { ok: true };

    const target = rows.find(r =>
      String(r.ass_assDay || "").trim() === assDay &&
      String(r.ass_empCode || "").trim() === empCode
    );

    if (!target) throw new Error("No row found for that employee/day");

    const res = submitNewAssignmentsData({
      token: payload.token,
      type: "batchEdit",
      items: [{
        ass_assCode: assCode,
        ass_assDay: assDay,
        ass_empCode: empCode,
        ass_workDesc: workDesc
      }]
    });

    if (res && res.error) throw new Error(res.error);
    return { ok: true };

  } catch (err) {
    return { error: err.message };
  }
}

function assignments_setWorkDescForEmpAllDays_(payload){
  try {
    if (!payload || !payload.token || !validateToken(payload.token)) throw new Error("Invalid session");
    if (!getManagerNameByToken(payload.token)) throw new Error("Invalid session");

    const session = initUserSessionPage(payload.token);
    if (!session || session.error) throw new Error("Session error");

    const perms = session.permissions || {};
    if (!perms.editAssignments) throw new Error("NO_PERMISSION");

    const assCode = String(payload.assCode || "").trim();
    const empCode = String(payload.empCode || "").trim();
    const workDesc = (payload.workDesc != null) ? String(payload.workDesc).trim() : "";

    if (!assCode || !empCode) throw new Error("Missing assCode/empCode");

    // Include inactive rows intentionally
    const requestedCols = ["ass_assCode","ass_assDay","ass_empCode"];
    const rows = getAssignmentsData(requestedCols, { ass_assCode: assCode }, { dateFormat: "dmy" }) || [];
    if (!rows.length) return { ok: true };

    const targets = rows.filter(r => String(r.ass_empCode || "").trim() === empCode);
    if (!targets.length) return { ok: true };

    const items = targets.map(r => ({
      ass_assCode: assCode,
      ass_assDay:  String(r.ass_assDay || "").trim(),
      ass_empCode: empCode,
      ass_workDesc: workDesc
    })).filter(it => it.ass_assDay);

    if (!items.length) return { ok: true };

    const res = submitNewAssignmentsData({
      token: payload.token,
      type: "batchEdit",
      items
    });

    if (res && res.error) throw new Error(res.error);
    return { ok: true };

  } catch (err) {
    return { error: err.message };
  }
}


// ===================================================================
// 11) Micro: ADD support employees
//
//     - assignments_addEmployeesToGroupDay_ : add selected employees to ONE day
//     - assignments_addEmployeesToGroup_    : add selected employees to ALL days
//
//  Behaviour:
//   ✅ If row exists but inactive -> reactivate it
//   ✅ If row doesn't exist -> append it (copying template day details)
//   ✅ Always sets ass_leadEmp = false for added support operatives
// ===================================================================

function assignments_addEmployeesToGroupDay_(payload) {
  try {
    if (!payload || !payload.token || !validateToken(payload.token)) throw new Error("Invalid session");
    if (!getManagerNameByToken(payload.token)) throw new Error("Invalid session");

    const session = initUserSessionPage(payload.token);
    if (!session || session.error) throw new Error("Session error");

    const perms = session.permissions || {};
    if (!perms.editAssignments) throw new Error("NO_PERMISSION");

    const assCode = String(payload.assCode || "").trim();
    const assDay  = String(payload.assDay  || "").trim();
    const addEmpCodes = Array.isArray(payload.addEmpCodes)
      ? payload.addEmpCodes.map(x => String(x).trim()).filter(Boolean)
      : [];

    if (!assCode || !assDay) throw new Error("Missing assCode/assDay");
    if (!addEmpCodes.length) return { ok: true };

    // Pull all rows for this assignment code (include inactive)
    const requestedCols = [
      "ass_assCode","ass_assDay","ass_empCode","ass_active","ass_leadEmp",

      // timing (needed for new rows)
      "ass_stDate","ass_stTime","ass_fiDate","ass_fiTime","ass_shiftType",

      // assignment details that must match
      "ass_assType","ass_courseType","ass_workDesc",
      "ass_clientName","ass_clientID",
      "ass_projName","ass_projID","ass_projAddress","ass_projPostcode","ass_sageID",

      // contacts
      "ass_clientContNamePrimary","ass_clientContMobilePrimary","ass_clientContIDPrimary",
      "ass_clientContNamesSecondary","ass_clientContMobilesSecondary","ass_clientContIDsSecondary",

      // parking + docs
      "ass_parkType","ass_parkDesc",
      "ass_ramsCodes","ass_drsCodes"
    ];

    const rows = getAssignmentsData(requestedCols, { ass_assCode: assCode }, { dateFormat: "dmy" }) || [];

    // Template for THIS day: prefer lead row, else any row for that day
    const dayRows = rows.filter(r => String(r.ass_assDay || "").trim() === assDay);
    if (!dayRows.length) throw new Error("No rows found for that day (cannot copy template)");

    const template = dayRows.find(r => r.ass_leadEmp === true) || dayRows[0];

    // Index existing by composite key (day+emp)
    const existingKey = new Set(
      rows.map(r => `${String(r.ass_assDay||"").trim()}|${String(r.ass_empCode||"").trim()}`)
    );

    const items = [];

    addEmpCodes.forEach(empCode => {
      const key = `${assDay}|${empCode}`;

      // If exists: just set active true and lead false (do not overwrite other fields)
      if (existingKey.has(key)) {
        items.push({
          ass_assCode: assCode,
          ass_assDay: assDay,
          ass_empCode: empCode,
          ass_active: true,
          ass_leadEmp: false
        });
        return;
      }

      // Missing: create a full row based on the template row for that day
      items.push({
        ass_assCode: assCode,
        ass_active: true,
        ass_assDay: assDay,
        ass_empCode: empCode,
        ass_leadEmp: false,

        ass_stDate: template.ass_stDate,
        ass_stTime: template.ass_stTime,
        ass_fiDate: template.ass_fiDate,
        ass_fiTime: template.ass_fiTime,
        ass_shiftType: template.ass_shiftType,

        ass_assType: template.ass_assType,
        ass_courseType: template.ass_courseType,
        ass_workDesc: template.ass_workDesc,

        ass_clientName: template.ass_clientName,
        ass_clientID: template.ass_clientID,
        ass_projName: template.ass_projName,
        ass_projID: template.ass_projID,
        ass_projAddress: template.ass_projAddress,
        ass_projPostcode: template.ass_projPostcode,
        ass_sageID: template.ass_sageID,

        ass_clientContNamePrimary: template.ass_clientContNamePrimary,
        ass_clientContMobilePrimary: template.ass_clientContMobilePrimary,
        ass_clientContIDPrimary: template.ass_clientContIDPrimary,

        ass_clientContNamesSecondary: template.ass_clientContNamesSecondary,
        ass_clientContMobilesSecondary: template.ass_clientContMobilesSecondary,
        ass_clientContIDsSecondary: template.ass_clientContIDsSecondary,

        ass_parkType: template.ass_parkType,
        ass_parkDesc: template.ass_parkDesc,

        ass_ramsCodes: template.ass_ramsCodes,
        ass_drsCodes: template.ass_drsCodes
      });
    });

    if (!items.length) return { ok: true, added: 0 };

    const res = submitNewAssignmentsData({
      token: payload.token,
      type: "upsertRows",
      items
    });

    if (res && res.error) throw new Error(res.error);

    return { ok: true };
  } catch (err) {
    return { error: err.message };
  }
}

function assignments_addEmployeesToGroup_(payload) {
  try {
    if (!payload || !payload.token || !validateToken(payload.token)) throw new Error("Invalid session");
    if (!getManagerNameByToken(payload.token)) throw new Error("Invalid session");

    const session = initUserSessionPage(payload.token);
    if (!session || session.error) throw new Error("Session error");

    const perms = session.permissions || {};
    if (!perms.editAssignments) throw new Error("NO_PERMISSION");

    const assCode = String(payload.assCode || "").trim();
    const addEmpCodes = Array.isArray(payload.addEmpCodes)
      ? payload.addEmpCodes.map(x => String(x).trim()).filter(Boolean)
      : [];

    if (!assCode) throw new Error("Missing assCode");
    if (!addEmpCodes.length) return { ok: true };

    // Pull all rows for this assignment code (include inactive)
    const requestedCols = [
      "ass_assCode","ass_assDay","ass_empCode","ass_active","ass_leadEmp",

      // timing (needed for new rows)
      "ass_stDate","ass_stTime","ass_fiDate","ass_fiTime","ass_shiftType",

      // assignment details that must match
      "ass_assType","ass_courseType","ass_workDesc",
      "ass_clientName","ass_clientID",
      "ass_projName","ass_projID","ass_projAddress","ass_projPostcode","ass_sageID",

      // contacts
      "ass_clientContNamePrimary","ass_clientContMobilePrimary","ass_clientContIDPrimary",
      "ass_clientContNamesSecondary","ass_clientContMobilesSecondary","ass_clientContIDsSecondary",

      // parking + docs
      "ass_parkType","ass_parkDesc",
      "ass_ramsCodes","ass_drsCodes"
    ];

    const rows = getAssignmentsData(requestedCols, { ass_assCode: assCode }, { dateFormat: "dmy" }) || [];
    if (!rows.length) return { ok: true, added: 0 };

    // ---- NEW RULE: only target days with at least one active row ----
    // Group rows by day
    const dayToRows = new Map();
    rows.forEach(r => {
      const day = String(r.ass_assDay || "").trim();
      if (!day) return;
      if (!dayToRows.has(day)) dayToRows.set(day, []);
      dayToRows.get(day).push(r);
    });

    // Eligible days: at least one active row exists on that day
    const eligibleDays = Array.from(dayToRows.keys())
      .filter(day => (dayToRows.get(day) || []).some(r => r.ass_active === true))
      .sort((a,b) => {
        const na = /^\d+$/.test(a) ? Number(a) : null;
        const nb = /^\d+$/.test(b) ? Number(b) : null;
        if (na != null && nb != null) return na - nb;
        return String(a).localeCompare(String(b));
      });

    // If EVERYTHING is cancelled, nothing to do (prevents resurrecting any days)
    if (!eligibleDays.length) return { ok: true, skippedAllDaysCancelled: true };

    // Existing composite keys day|emp (includes inactive rows)
    const existingKey = new Set(
      rows.map(r => `${String(r.ass_assDay||"").trim()}|${String(r.ass_empCode||"").trim()}`)
    );

    const items = [];

    eligibleDays.forEach(day => {
      const dayRows = dayToRows.get(day) || [];
      if (!dayRows.length) return;

      // Template for that day (prefer lead row, else any row)
      const template = dayRows.find(r => r.ass_leadEmp === true) || dayRows[0];

      addEmpCodes.forEach(empCode => {
        const key = `${day}|${empCode}`;

        // If exists (even inactive): reactivate BUT ONLY on eligible days
        if (existingKey.has(key)) {
          items.push({
            ass_assCode: assCode,
            ass_assDay: day,
            ass_empCode: empCode,
            ass_active: true,
            ass_leadEmp: false
          });
          return;
        }

        // Missing: create a full row based on that day’s template
        items.push({
          ass_assCode: assCode,
          ass_active: true,
          ass_assDay: day,
          ass_empCode: empCode,
          ass_leadEmp: false,

          ass_stDate: template.ass_stDate,
          ass_stTime: template.ass_stTime,
          ass_fiDate: template.ass_fiDate,
          ass_fiTime: template.ass_fiTime,
          ass_shiftType: template.ass_shiftType,

          ass_assType: template.ass_assType,
          ass_courseType: template.ass_courseType,
          ass_workDesc: template.ass_workDesc,

          ass_clientName: template.ass_clientName,
          ass_clientID: template.ass_clientID,
          ass_projName: template.ass_projName,
          ass_projID: template.ass_projID,
          ass_projAddress: template.ass_projAddress,
          ass_projPostcode: template.ass_projPostcode,
          ass_sageID: template.ass_sageID,

          ass_clientContNamePrimary: template.ass_clientContNamePrimary,
          ass_clientContMobilePrimary: template.ass_clientContMobilePrimary,
          ass_clientContIDPrimary: template.ass_clientContIDPrimary,

          ass_clientContNamesSecondary: template.ass_clientContNamesSecondary,
          ass_clientContMobilesSecondary: template.ass_clientContMobilesSecondary,
          ass_clientContIDsSecondary: template.ass_clientContIDsSecondary,

          ass_parkType: template.ass_parkType,
          ass_parkDesc: template.ass_parkDesc,

          ass_ramsCodes: template.ass_ramsCodes,
          ass_drsCodes: template.ass_drsCodes
        });
      });
    });

    if (!items.length) return { ok: true, added: 0 };

    const res = submitNewAssignmentsData({
      token: payload.token,
      type: "upsertRows",
      items
    });

    if (res && res.error) throw new Error(res.error);

    return { ok: true };
  } catch (err) {
    return { error: err.message };
  }
}

