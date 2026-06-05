# 360-Feedback-Evaluation-System
360° Feedback Evaluation System
// ============================================================
// QIU R2TMC — 360° Feedback Google Apps Script v2
// Updated: June 2026 | Looker Studio-ready column structure
// ============================================================
// SETUP:
// 1. Go to https://script.google.com → New project
// 2. Paste this entire script
// 3. Replace SHEET_ID below with your actual Sheet ID
// 4. Deploy → New deployment → Web app
//    Execute as: Me | Who has access: Anyone
// 5. Copy Web App URL → paste into HTML config
// ============================================================

const SHEET_ID   = "15NBctjSzNiM-hk15UAQ3ecUFe-S1Gdpguz6R4X5a1wA"; // ← your Sheet ID
const SHEET_NAME = "360_Submissions";

// ── EXACT HEADERS for Looker Studio ──────────────────────────
const HEADERS = [
  "Timestamp",        // A - ISO datetime string
  "Evaluatee_Name",   // B - Full name + designation
  "Evaluator_Name",   // C - Evaluator full name
  "Period",           // D - e.g. 1st Semester 2026 (January – June)
  "Committee",        // E - DRCC / IQA / RMC / TEC / WOC / HCES
  "Perspective",      // F - Self / Team Member (Peer) / Team Leader
  "Role",             // G - Team Leader / Member / etc.
  "Q1_Score",         // H - 1–5
  "Q2_Score",         // I - 1–5
  "Q3_Score",         // J - 1–5
  "Q4_Score",         // K - 1–5
  "Q5_Score",         // L - 1–5
  "Q6_Score",         // M - 1–5 (extra items)
  "Q7_Score",         // N - 1–5
  "Q8_Score",         // O - 1–5
  "Q9_Score",         // P - 1–5
  "Q10_Score",        // Q - 1–5
  "Average_Score",    // R - computed average
  "Rating_Label",     // S - Outstanding / Very Satisfactory / etc.
  "Comments",         // T - open-ended
  "Submission_Key"    // U - duplicate detection key
];

// ── GET: health check ─────────────────────────────────────────
function doGet(e) {
  return ContentService
    .createTextOutput(JSON.stringify({ status: "ok", message: "360 Feedback API live." }))
    .setMimeType(ContentService.MimeType.JSON);
}

// ── POST: router ──────────────────────────────────────────────
function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const action  = payload.action || "submit";
    if (action === "submit") return handleSubmit(payload.data);
    if (action === "fetch")  return handleFetch();
    if (action === "delete") return handleDelete(payload.rowIndex);
    if (action === "clear")  return handleClear();
    return jsonResponse({ ok: false, error: "Unknown action." });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

// ── SUBMIT ────────────────────────────────────────────────────
function handleSubmit(data) {
  const ss    = SpreadsheetApp.openById(SHEET_ID);
  let   sheet = ss.getSheetByName(SHEET_NAME);

  // Create sheet + headers if first run
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length)
         .setFontWeight("bold")
         .setBackground("#1a5276")
         .setFontColor("#ffffff");
    sheet.setFrozenRows(1);
  }

  // Duplicate check
  const key = data.Submission_Key || "";
  if (key) {
    const existing = sheet.getDataRange().getValues();
    const keyCol   = HEADERS.indexOf("Submission_Key");
    if (existing.slice(1).some(r => r[keyCol] === key)) {
      return jsonResponse({ ok: false, error: "Duplicate submission detected." });
    }
  }

  // Build row in exact header order
  const scores = [
    data.Q1_Score  || "", data.Q2_Score  || "", data.Q3_Score  || "",
    data.Q4_Score  || "", data.Q5_Score  || "", data.Q6_Score  || "",
    data.Q7_Score  || "", data.Q8_Score  || "", data.Q9_Score  || "",
    data.Q10_Score || ""
  ];

  const row = [
    new Date().toISOString(),
    data.Evaluatee_Name  || "",
    data.Evaluator_Name  || "",
    data.Period          || "",
    data.Committee       || "",
    data.Perspective     || "",
    data.Role            || "",
    ...scores,
    data.Average_Score   || "",
    data.Rating_Label    || "",
    data.Comments        || "",
    key
  ];

  sheet.appendRow(row);
  return jsonResponse({ ok: true, message: "Submission saved." });
}

// ── FETCH all rows ────────────────────────────────────────────
function handleFetch() {
  const ss    = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) return jsonResponse({ ok: true, data: [] });

  const rows    = sheet.getDataRange().getValues();
  const headers = rows[0];
  const data    = rows.slice(1).map((r, i) => {
    const obj = { _rowIndex: i + 2 };
    headers.forEach((h, j) => obj[h] = r[j]);
    return obj;
  });
  return jsonResponse({ ok: true, data });
}

// ── DELETE a row ──────────────────────────────────────────────
function handleDelete(rowIndex) {
  const ss    = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet || !rowIndex) return jsonResponse({ ok: false, error: "Invalid row." });
  sheet.deleteRow(rowIndex);
  return jsonResponse({ ok: true, message: "Row deleted." });
}

// ── CLEAR all data (keep headers) ────────────────────────────
function handleClear() {
  const ss    = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) return jsonResponse({ ok: false, error: "Sheet not found." });
  const last = sheet.getLastRow();
  if (last > 1) sheet.deleteRows(2, last - 1);
  return jsonResponse({ ok: true, message: "All submissions cleared." });
}

// ── Helper ────────────────────────────────────────────────────
function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
