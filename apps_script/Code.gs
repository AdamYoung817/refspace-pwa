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
const STORAGE_FOLDER_ID = "YOUR_STORAGE_FOLDER_ID";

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
        capabilities: { driveUpload: true, driveDelete: true, appendPapers: true },
        syncedAt: new Date().toISOString()
      });
    }

    return jsonOut_(listPapers_());
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}

function appendPapers_(sheet, inputPapers) {
  if (!Array.isArray(inputPapers) || inputPapers.length === 0) {
    return { ok: true, action: "append_papers", added: [], skippedDuplicates: [], totalRows: Math.max(0, sheet.getLastRow() - 1) };
  }

  // Read existing DOIs, Citation Keys, and Titles for server-side deduplication
  const lastRow = sheet.getLastRow();
  const existingDois = {};
  const existingKeys = {};
  const existingTitles = {};

  if (lastRow >= 2) {
    const numRows = lastRow - 1;
    const vals = sheet.getRange(2, 1, numRows, COL_CITE_KEY).getDisplayValues();
    const doiRich = sheet.getRange(2, COL_DOI, numRows, 1).getRichTextValues();
    const doiFormulas = sheet.getRange(2, COL_DOI, numRows, 1).getFormulas();
    for (let i = 0; i < numRows; i++) {
      const t = (vals[i][COL_TITLE - 1] || "").trim().toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();
      const k = (vals[i][COL_CITE_KEY - 1] || "").trim().toLowerCase();
      const dDisp = (vals[i][COL_DOI - 1] || "").trim();
      const dUrl = normalizeDoiUrl_(extractUrl_(doiRich[i][0], doiFormulas[i][0], dDisp), dDisp);
      const dNorm = (dUrl || dDisp).replace(/^https?:\/\/(dx\.)?doi\.org\//i, "").trim().toLowerCase();
      if (t) existingTitles[t] = true;
      if (k) existingKeys[k] = true;
      if (dNorm) existingDois[dNorm] = true;
    }
  }

  const added = [];
  const skippedDuplicates = [];
  let writeRow = Math.max(2, lastRow + 1);

  for (let idx = 0; idx < inputPapers.length; idx++) {
    const p = inputPapers[idx] || {};
    const title = String(p.title || "").trim();
    if (!title) continue;

    const titleNorm = title.toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();
    const doiUrl = normalizeDoiUrl_(String(p.doiLink || "").trim(), String(p.doiLink || "").trim());
    const doiNorm = doiUrl.replace(/^https?:\/\/(dx\.)?doi\.org\//i, "").trim().toLowerCase();

    if ((doiNorm && existingDois[doiNorm]) || (titleNorm && existingTitles[titleNorm])) {
      skippedDuplicates.push({ title: title, doiLink: doiUrl, citationKey: String(p.citationKey || "").trim() });
      continue;
    }

    // Ensure unique Citation Key
    let citeKey = String(p.citationKey || "").trim();
    if (citeKey && existingKeys[citeKey.toLowerCase()]) {
      const suffixes = "abcdefghijklmnopqrstuvwxyz";
      for (let s = 0; s < suffixes.length; s++) {
        const cand = citeKey + suffixes[s];
        if (!existingKeys[cand.toLowerCase()]) {
          citeKey = cand;
          break;
        }
      }
    }

    const kws = Array.isArray(p.keywords)
      ? p.keywords.map(function (x) { return String(x || "").trim(); }).filter(Boolean)
      : [];

    const neededLastCol = Math.max(sheet.getLastColumn(), COL_KW_START + kws.length - 1, COL_KW_START);
    if (neededLastCol > sheet.getMaxColumns()) {
      sheet.insertColumnsAfter(sheet.getMaxColumns(), neededLastCol - sheet.getMaxColumns());
    }
    if (writeRow > sheet.getMaxRows()) {
      sheet.insertRowsAfter(sheet.getMaxRows(), 20);
    }

    const rowWidth = neededLastCol;
    const rowVals = new Array(rowWidth).fill("");
    rowVals[COL_TITLE - 1] = title;
    rowVals[COL_AUTHORS - 1] = String(p.authors || "").trim();
    rowVals[COL_DOI - 1] = doiUrl;
    rowVals[COL_JOURNAL - 1] = String(p.journal || "").trim();
    rowVals[COL_DATE - 1] = String(p.publishDate || "").trim();
    rowVals[COL_CITE_KEY - 1] = citeKey;
    rowVals[COL_STATUS - 1] = String(p.status || "To Read").trim();
    rowVals[COL_TYPE - 1] = String(p.type || "Article").trim();
    rowVals[COL_ABSTRACT - 1] = String(p.abstract || "").trim();
    for (let j = 0; j < kws.length; j++) {
      rowVals[COL_KW_START - 1 + j] = kws[j];
    }

    const rowRange = sheet.getRange(writeRow, 1, 1, rowWidth);
    rowRange.setValues([rowVals]);
    rowRange.setFontFamily("Arial");
    rowRange.setFontSize(10);
    rowRange.setVerticalAlignment("top");
    rowRange.setWrap(true);
    rowRange.setBackground(writeRow % 2 === 0 ? "#F7F9FC" : "#FFFFFF");
    rowRange.setBorder(true, true, true, true, true, true, "#D9E1EC", SpreadsheetApp.BorderStyle.SOLID);
    sheet.setRowHeight(writeRow, 60);

    // Bold title
    sheet.getRange(writeRow, COL_TITLE).setFontWeight("bold");
    // Center Publish Date, Status, Type
    sheet.getRange(writeRow, COL_DATE).setHorizontalAlignment("center");
    sheet.getRange(writeRow, COL_STATUS).setHorizontalAlignment("center");
    sheet.getRange(writeRow, COL_TYPE).setHorizontalAlignment("center");

    // Clickable DOI Link
    if (doiUrl) {
      const doiRt = SpreadsheetApp.newRichTextValue().setText(doiUrl).setLinkUrl(doiUrl).build();
      sheet.getRange(writeRow, COL_DOI).setRichTextValue(doiRt);
    }

    // Clickable Google Drive PDF link on Citation Key (if downloaded)
    const pdfUrl = String(p.pdfUrl || "").trim();
    if (citeKey && pdfUrl && /^https?:\/\//i.test(pdfUrl)) {
      const ckRt = SpreadsheetApp.newRichTextValue().setText(citeKey).setLinkUrl(pdfUrl).build();
      sheet.getRange(writeRow, COL_CITE_KEY).setRichTextValue(ckRt);
    }

    // Subtle keyword tint for populated tail cells
    if (kws.length > 0) {
      sheet.getRange(writeRow, COL_KW_START, 1, kws.length).setBackground(writeRow % 2 === 0 ? "#EEF4FA" : "#F5F8FC");
    }

    if (doiNorm) existingDois[doiNorm] = true;
    if (titleNorm) existingTitles[titleNorm] = true;
    if (citeKey) existingKeys[citeKey.toLowerCase()] = true;

    added.push({ rowNumber: writeRow, citationKey: citeKey, title: title, doiLink: doiUrl, pdfUrl: pdfUrl });
    writeRow++;
  }

  SpreadsheetApp.flush();
  return {
    ok: true,
    action: "append_papers",
    added: added,
    skippedDuplicates: skippedDuplicates,
    totalRows: Math.max(0, sheet.getLastRow() - 1),
    updatedAt: new Date().toISOString()
  };
}

function sanitizePdfFilename_(citationKey, title) {
  const ck = String(citationKey || "Paper").trim().replace(/[<>:"/\\|?*\x00-\x1f]+/g, "_");
  let t = String(title || "").replace(/[<>:"/\\|?*\x00-\x1f]+/g, " ").replace(/\s+/g, " ").trim().replace(/^[.\s]+|[.\s]+$/g, "");
  const maxTitleLen = Math.max(40, 185 - ck.length - 5);
  if (t.length > maxTitleLen) {
    t = t.slice(0, maxTitleLen).replace(/\s+\S*$/, "").replace(/[\s.,\-–]+$/, "");
  }
  return t ? (ck + " " + t + ".pdf") : (ck + ".pdf");
}

function savePdfToStorage_(fileName, pdfBase64) {
  if (!STORAGE_FOLDER_ID || STORAGE_FOLDER_ID === "YOUR_STORAGE_FOLDER_ID") {
    throw new Error("STORAGE_FOLDER_ID is not set in Code.gs.");
  }
  const cleanB64 = String(pdfBase64 || "").replace(/^data:application\/pdf;base64,/i, "").trim();
  if (!cleanB64) {
    throw new Error("Empty PDF data received.");
  }
  const bytes = Utilities.base64Decode(cleanB64);
  if (!bytes || bytes.length < 1024) {
    throw new Error("PDF file appears empty or invalid.");
  }

  const folder = DriveApp.getFolderById(STORAGE_FOLDER_ID);
  // Avoid creating duplicate copies if a file with the exact same name already exists in Storage
  const existing = folder.getFilesByName(fileName);
  let file;
  if (existing.hasNext()) {
    file = existing.next();
  } else {
    const blob = Utilities.newBlob(bytes, "application/pdf", fileName);
    file = folder.createFile(blob);
  }
  const fid = file.getId();
  return {
    fileId: fid,
    fileName: file.getName(),
    pdfUrl: "https://drive.google.com/file/d/" + fid + "/view?usp=drivesdk"
  };
}

function findRowForUpload_(sheet, targetKey, doiLink, citationKey, title) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const numRows = lastRow - 1;
  const vals = sheet.getRange(2, 1, numRows, COL_CITE_KEY).getDisplayValues();

  const normKey = function (s) { return String(s || "").trim().toLowerCase(); };
  const normDoi = function (s) { return String(s || "").replace(/^https?:\/\/(dx\.)?doi\.org\//i, "").trim().toLowerCase(); };
  const normTitle = function (s) { return String(s || "").trim().toLowerCase().replace(/[^a-z0-9]+/g, " ").trim(); };

  const tKey = normKey(targetKey);
  if (tKey) {
    for (let i = 0; i < numRows; i++) {
      if (normKey(vals[i][COL_CITE_KEY - 1]) === tKey) return i + 2;
    }
  }

  const pDoi = normDoi(doiLink);
  if (pDoi) {
    const doiRich = sheet.getRange(2, COL_DOI, numRows, 1).getRichTextValues();
    const doiFormulas = sheet.getRange(2, COL_DOI, numRows, 1).getFormulas();
    for (let i = 0; i < numRows; i++) {
      const disp = (vals[i][COL_DOI - 1] || "").trim();
      const url = normalizeDoiUrl_(extractUrl_(doiRich[i][0], doiFormulas[i][0], disp), disp);
      if (normDoi(url || disp) === pDoi) return i + 2;
    }
  }

  const cKey = normKey(citationKey);
  if (cKey) {
    for (let i = 0; i < numRows; i++) {
      if (normKey(vals[i][COL_CITE_KEY - 1]) === cKey) return i + 2;
    }
  }

  const pTitle = normTitle(title);
  if (pTitle) {
    for (let i = 0; i < numRows; i++) {
      if (normTitle(vals[i][COL_TITLE - 1]) === pTitle) return i + 2;
    }
  }

  return -1;
}

function uploadPdf_(sheet, body) {
  const paper = body.paper || {};
  const targetKey = String(body.targetCitationKey || "").trim();
  const rowNum = findRowForUpload_(sheet, targetKey, paper.doiLink, paper.citationKey, paper.title);

  // Case 1: Attach PDF to an existing row in Literature_Library
  if (rowNum >= 2) {
    const existingRow = sheet.getRange(rowNum, 1, 1, COL_ABSTRACT).getDisplayValues()[0];
    const canonicalTitle = (existingRow[COL_TITLE - 1] || paper.title || "").trim();
    const canonicalKey = (existingRow[COL_CITE_KEY - 1] || paper.citationKey || "").trim();
    const fileName = sanitizePdfFilename_(canonicalKey, canonicalTitle);
    const saved = savePdfToStorage_(fileName, body.pdfBase64);

    // Link Citation Key cell (Col F) directly to the newly uploaded Google Drive PDF
    const ckCell = sheet.getRange(rowNum, COL_CITE_KEY);
    const ckRt = SpreadsheetApp.newRichTextValue().setText(canonicalKey).setLinkUrl(saved.pdfUrl).build();
    ckCell.setRichTextValue(ckRt);

    // Backfill any blank core metadata fields (Abstract, Authors, DOI, Journal, Publish Date) if extracted
    const backfilled = {};
    const fillIfBlank = function (colIdx, key, val) {
      const cur = (existingRow[colIdx - 1] || "").trim();
      const nv = String(val || "").trim();
      if (!cur && nv) {
        sheet.getRange(rowNum, colIdx).setValue(nv);
        backfilled[key] = nv;
      }
    };
    fillIfBlank(COL_AUTHORS, "authors", paper.authors);
    fillIfBlank(COL_JOURNAL, "journal", paper.journal);
    fillIfBlank(COL_DATE, "publishDate", paper.publishDate);
    fillIfBlank(COL_ABSTRACT, "abstract", paper.abstract);
    const curDoi = (existingRow[COL_DOI - 1] || "").trim();
    const newDoi = normalizeDoiUrl_(String(paper.doiLink || "").trim(), String(paper.doiLink || "").trim());
    if (!curDoi && newDoi) {
      const doiRt = SpreadsheetApp.newRichTextValue().setText(newDoi).setLinkUrl(newDoi).build();
      sheet.getRange(rowNum, COL_DOI).setRichTextValue(doiRt);
      backfilled.doiLink = newDoi;
    }

    SpreadsheetApp.flush();
    return {
      ok: true,
      action: "upload_pdf",
      mode: "attached",
      rowNumber: rowNum,
      citationKey: canonicalKey,
      title: canonicalTitle,
      fileName: saved.fileName,
      pdfUrl: saved.pdfUrl,
      abstractUpdated: Boolean(backfilled.abstract),
      backfilled: backfilled,
      updatedAt: new Date().toISOString()
    };
  }

  // Case 2: Brand-new paper — save renamed PDF to Storage and append linked row to Literature_Library
  const title = String(paper.title || "").trim();
  const citeKey = String(paper.citationKey || "").trim();
  if (!title || !citeKey) {
    return { ok: false, error: "Title and Citation Key are required to add a new paper." };
  }

  // Ensure Citation Key is unique before naming the file
  const lastRow = sheet.getLastRow();
  const existingKeys = {};
  if (lastRow >= 2) {
    const keys = sheet.getRange(2, COL_CITE_KEY, lastRow - 1, 1).getDisplayValues();
    for (let i = 0; i < keys.length; i++) {
      const k = (keys[i][0] || "").trim().toLowerCase();
      if (k) existingKeys[k] = true;
    }
  }
  let finalKey = citeKey;
  if (existingKeys[finalKey.toLowerCase()]) {
    const suffixes = "abcdefghijklmnopqrstuvwxyz";
    for (let s = 0; s < suffixes.length; s++) {
      if (!existingKeys[(citeKey + suffixes[s]).toLowerCase()]) {
        finalKey = citeKey + suffixes[s];
        break;
      }
    }
  }

  const fileName = sanitizePdfFilename_(finalKey, title);
  const saved = savePdfToStorage_(fileName, body.pdfBase64);

  const newPaper = {
    title: title,
    authors: String(paper.authors || "").trim(),
    doiLink: String(paper.doiLink || "").trim(),
    journal: String(paper.journal || "").trim(),
    publishDate: String(paper.publishDate || "").trim(),
    citationKey: finalKey,
    pdfUrl: saved.pdfUrl,
    status: String(paper.status || "To Read").trim(),
    type: String(paper.type || "Article").trim(),
    abstract: String(paper.abstract || "").trim(),
    keywords: Array.isArray(paper.keywords) ? paper.keywords : []
  };

  const appendRes = appendPapers_(sheet, [newPaper]);
  const addedItem = (appendRes.added && appendRes.added[0]) || null;

  return {
    ok: true,
    action: "upload_pdf",
    mode: "added",
    rowNumber: addedItem ? addedItem.rowNumber : sheet.getLastRow(),
    citationKey: addedItem ? addedItem.citationKey : finalKey,
    title: title,
    fileName: saved.fileName,
    pdfUrl: saved.pdfUrl,
    paper: newPaper,
    updatedAt: new Date().toISOString()
  };
}

function extractDriveFileId_(url) {
  const s = String(url || "").trim();
  if (!s) return "";
  let m = s.match(/\/file\/d\/([A-Za-z0-9_-]{10,})/);
  if (m && m[1]) return m[1];
  m = s.match(/[?&]id=([A-Za-z0-9_-]{10,})/);
  if (m && m[1]) return m[1];
  return "";
}

function deletePdf_(sheet, body) {
  const rowNum = findRowByKeyOrTitle_(sheet, body.citationKey, body.title);
  if (rowNum === -1) {
    return { ok: false, error: "Paper not found in spreadsheet. Try syncing first." };
  }

  const ckCell = sheet.getRange(rowNum, COL_CITE_KEY);
  const citeKey = (ckCell.getDisplayValue() || "").trim();
  const pdfUrl = extractUrl_(ckCell.getRichTextValue(), ckCell.getFormula(), "");
  const fileId = extractDriveFileId_(pdfUrl || body.pdfUrl);

  let trashed = false;
  let trashNote = "";
  if (fileId) {
    try {
      const f = DriveApp.getFileById(fileId);
      if (!f.isTrashed()) {
        f.setTrashed(true);
      }
      trashed = true;
    } catch (err) {
      trashNote = "Drive file could not be trashed (it may already be deleted or inaccessible): " + String(err);
    }
  } else {
    trashNote = "No Drive file ID found; unlinked cell only.";
  }

  // Clear hyperlink from Citation Key cell while keeping the Citation Key text
  const plainRt = SpreadsheetApp.newRichTextValue().setText(citeKey).build();
  ckCell.setRichTextValue(plainRt);
  ckCell.setFontColor("#1A1A1A");
  ckCell.setFontLine("none");
  SpreadsheetApp.flush();

  return {
    ok: true,
    action: "delete_pdf",
    rowNumber: rowNum,
    citationKey: citeKey,
    trashedFileId: fileId,
    trashed: trashed,
    note: trashNote,
    updatedAt: new Date().toISOString()
  };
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

    if (!lock.tryLock(25000)) {
      return jsonOut_({ ok: false, error: "Spreadsheet is busy, please retry in a moment." });
    }

    const sheet = getTargetSheet_();
    const action = (body.action || "").toLowerCase();

    if (action === "append_papers") {
      return jsonOut_(appendPapers_(sheet, body.papers));
    }
    if (action === "upload_pdf") {
      return jsonOut_(uploadPdf_(sheet, body));
    }
    if (action === "delete_pdf") {
      return jsonOut_(deletePdf_(sheet, body));
    }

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
