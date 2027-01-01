/**
 * RefSpace Literature Library — Google Apps Script Two-Way Sync Bridge
 *
 * HOW TO DEPLOY (2 minutes):
 * 1. Open your "Literature_Library" Google Sheet.
 * 2. Go to Extensions -> Apps Script.
 * 3. Delete any placeholder code and paste this entire file.
 * 4. Change API_SECRET below to your own personal passphrase / PIN.
 * 5. Click Deploy -> New deployment -> Select type: Web app
 *      - Execute as: Me
 *      - Who has access: Anyone
 * 6. Authorize once, copy the Web App URL (ends in /exec),
 *    and paste both the URL and your API_SECRET into the RefSpace PWA Settings.
 */

const API_SECRET = "CHANGE_ME_TO_YOUR_PIN";
const SHEET_NAME = "Literature";

// 1-indexed column positions matching Literature_Library
const COL_TITLE = 1;        // A
const COL_AUTHORS = 2;      // B
const COL_DOI = 3;          // C
const COL_JOURNAL = 4;      // D
const COL_DATE = 5;         // E
const COL_CITE_KEY = 6;     // F (carries embedded Google Drive PDF hyperlink)
const COL_STATUS = 7;       // G
const COL_TYPE = 8;         // H
const COL_ABSTRACT = 9;     // I
const COL_KW_START = 10;    // J+ (Keywords & Notes tail columns)

function getTargetSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function extractUrl_(richTextVal, formulaStr, displayVal) {
  // 1. RichText link on whole cell
  if (richTextVal) {
    const whole = richTextVal.getLinkUrl();
    if (whole) return whole;
    // 2. RichText link on any run inside cell
    const runs = richTextVal.getRuns();
    if (runs) {
      for (let i = 0; i < runs.length; i++) {
        const u = runs[i].getLinkUrl();
        if (u) return u;
      }
    }
  }
  // 3. =HYPERLINK("url", "label") formula
  if (formulaStr) {
    const m = formulaStr.match(/HYPERLINK\s*\(\s*"([^"]+)"/i);
    if (m && m[1]) return m[1];
  }
  // 4. Plain URL text
  if (displayVal && /^https?:\/\//i.test(displayVal.trim())) {
    return displayVal.trim();
  }
  return "";
}

function normalizeDoiUrl_(url, displayVal) {
  if (url) return url;
  const s = (displayVal || "").trim();
  if (!s) return "";
  if (/^https?:\/\//i.test(s)) return s;
  if (/^10\.\d{4,9}\//.test(s)) return "https://doi.org/" + s;
  return "";
}

function listPapers_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getTargetSheet_();
  const lastRow = sheet.getLastRow();
  const lastCol = Math.max(sheet.getLastColumn(), COL_KW_START);

  if (lastRow < 2) {
    return {
      ok: true,
      sheetName: sheet.getName(),
      spreadsheetUrl: ss.getUrl(),
      syncedAt: new Date().toISOString(),
      count: 0,
      papers: []
    };
  }

  const numRows = lastRow - 1;
  const displayRows = sheet.getRange(2, 1, numRows, lastCol).getDisplayValues();

  // Batch-read hyperlinks on DOI (Col C) and Citation Key (Col F)
  const doiRange = sheet.getRange(2, COL_DOI, numRows, 1);
  const doiRich = doiRange.getRichTextValues();
  const doiFormulas = doiRange.getFormulas();

  const ckRange = sheet.getRange(2, COL_CITE_KEY, numRows, 1);
  const ckRich = ckRange.getRichTextValues();
  const ckFormulas = ckRange.getFormulas();

  const papers = [];
  for (let i = 0; i < numRows; i++) {
    const row = displayRows[i];
    const title = (row[COL_TITLE - 1] || "").trim();
    const citeKey = (row[COL_CITE_KEY - 1] || "").trim();

    // Skip completely blank rows
    if (!title && !citeKey) continue;

    const doiDisplay = (row[COL_DOI - 1] || "").trim();
    const doiUrl = normalizeDoiUrl_(
      extractUrl_(doiRich[i][0], doiFormulas[i][0], doiDisplay),
      doiDisplay
    );
    const pdfUrl = extractUrl_(ckRich[i][0], ckFormulas[i][0], "");

    const keywords = [];
    for (let c = COL_KW_START - 1; c < row.length; c++) {
      const kw = (row[c] || "").trim();
      if (kw) keywords.push(kw);
    }

    papers.push({
      rowNumber: i + 2,
      title: title,
      authors: (row[COL_AUTHORS - 1] || "").trim(),
      doiLink: doiUrl || doiDisplay,
      journal: (row[COL_JOURNAL - 1] || "").trim(),
      publishDate: (row[COL_DATE - 1] || "").trim(),
      citationKey: citeKey,
      pdfUrl: pdfUrl,
      status: (row[COL_STATUS - 1] || "").trim(),
      type: (row[COL_TYPE - 1] || "").trim(),
      abstract: (row[COL_ABSTRACT - 1] || "").trim(),
      keywords: keywords
    });
  }

  return {
    ok: true,
    sheetName: sheet.getName(),
    spreadsheetUrl: ss.getUrl(),
    syncedAt: new Date().toISOString(),
    count: papers.length,
    papers: papers
  };
}

function findRowByKeyOrTitle_(sheet, citationKey, title) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const numRows = lastRow - 1;
  const targetKey = (citationKey || "").trim().toLowerCase();
  const targetTitle = (title || "").trim().toLowerCase();

  // Match by Citation Key (Col F) first — safe even if new rows were inserted above!
  if (targetKey) {
    const keys = sheet.getRange(2, COL_CITE_KEY, numRows, 1).getDisplayValues();
    for (let i = 0; i < keys.length; i++) {
      if ((keys[i][0] || "").trim().toLowerCase() === targetKey) {
        return i + 2;
      }
    }
  }

  // Fallback match by exact Title (Col A)
  if (targetTitle) {
    const titles = sheet.getRange(2, COL_TITLE, numRows, 1).getDisplayValues();
    for (let i = 0; i < titles.length; i++) {
      if ((titles[i][0] || "").trim().toLowerCase() === targetTitle) {
        return i + 2;
      }
    }
  }

  return -1;
}

function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    const token = (params.token || "").trim();
    if (!API_SECRET || API_SECRET === "CHANGE_ME_TO_YOUR_PIN") {
      return jsonOut_({
        ok: false,
        error: "Please set a custom API_SECRET in Code.gs and redeploy."
      });
    }
    if (token !== API_SECRET) {
      return jsonOut_({ ok: false, error: "Unauthorized: invalid PIN / secret token." });
    }

    const action = (params.action || "list").toLowerCase();
    if (action === "ping") {
      const sheet = getTargetSheet_();
      return jsonOut_({
        ok: true,
        sheetName: sheet.getName(),
        spreadsheetUrl: SpreadsheetApp.getActiveSpreadsheet().getUrl(),
        rows: Math.max(0, sheet.getLastRow() - 1),
        syncedAt: new Date().toISOString()
      });
    }

    return jsonOut_(listPapers_());
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    const body = JSON.parse(raw);

    if (!API_SECRET || API_SECRET === "CHANGE_ME_TO_YOUR_PIN") {
      return jsonOut_({
        ok: false,
        error: "Please set a custom API_SECRET in Code.gs and redeploy."
      });
    }
    if ((body.token || "").trim() !== API_SECRET) {
      return jsonOut_({ ok: false, error: "Unauthorized: invalid PIN / secret token." });
    }

    if (!lock.tryLock(10000)) {
      return jsonOut_({ ok: false, error: "Spreadsheet is busy, please retry in a moment." });
    }

    const sheet = getTargetSheet_();
    const action = (body.action || "").toLowerCase();
    const rowNum = findRowByKeyOrTitle_(sheet, body.citationKey, body.title);
    if (rowNum === -1) {
      return jsonOut_({
        ok: false,
        error: "Paper not found in spreadsheet (it may have been renamed or deleted). Try syncing first."
      });
    }

    if (action === "update_keywords") {
      const inputKws = Array.isArray(body.keywords) ? body.keywords : [];
      const cleanKws = [];
      for (let i = 0; i < inputKws.length; i++) {
        const s = String(inputKws[i] || "").trim();
        if (s) cleanKws.push(s);
      }

      const currentLastCol = Math.max(sheet.getLastColumn(), COL_KW_START);
      const neededLastCol = Math.max(currentLastCol, COL_KW_START + cleanKws.length - 1);

      // Expand sheet columns automatically if user adds more keywords than current width
      if (neededLastCol > sheet.getMaxColumns()) {
        sheet.insertColumnsAfter(sheet.getMaxColumns(), neededLastCol - sheet.getMaxColumns());
      }

      const width = neededLastCol - COL_KW_START + 1;
      const outRow = [];
      for (let i = 0; i < width; i++) {
        outRow.push(i < cleanKws.length ? cleanKws[i] : "");
      }

      const targetRange = sheet.getRange(rowNum, COL_KW_START, 1, width);
      targetRange.setValues([outRow]);
      targetRange.setWrap(true);
      targetRange.setVerticalAlignment("top");
      SpreadsheetApp.flush();

      return jsonOut_({
        ok: true,
        action: "update_keywords",
        rowNumber: rowNum,
        citationKey: body.citationKey || "",
        keywords: cleanKws,
        updatedAt: new Date().toISOString()
      });
    }

    if (action === "update_status") {
      const status = String(body.status || "").trim();
      sheet.getRange(rowNum, COL_STATUS).setValue(status);
      SpreadsheetApp.flush();
      return jsonOut_({
        ok: true,
        action: "update_status",
        rowNumber: rowNum,
        citationKey: body.citationKey || "",
        status: status,
        updatedAt: new Date().toISOString()
      });
    }

    return jsonOut_({ ok: false, error: "Unsupported action: " + action });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}
