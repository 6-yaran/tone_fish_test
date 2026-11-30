/**
 * Tone Fish recognition log collector (Google Apps Script web app).
 *
 * Receives the recognition log the game POSTs at the end of each game and appends one row:
 *   A receivedAt | B playerId | C version | D accuracy | E syllables | F.. full JSON
 * One sheet cell holds at most 50,000 characters, so the JSON is split over F, G, H, ... (45,000 each);
 * log-convert.html joins them again.
 *
 * Setup
 *  1. Create a Google Sheet (sheets.new) and name it, e.g. "Tone Fish logs".
 *  2. Extensions → Apps Script. Delete what is in Code.gs, paste this whole file, Save.
 *  3. Deploy → New deployment → gear icon → Web app.
 *       Execute as: Me      Who has access: Anyone
 *     Deploy, then allow the permissions it asks for (your own account, this sheet only).
 *  4. Copy the "Web app URL" (https://script.google.com/macros/s/…/exec).
 *     Paste it into index.html:  const LOG_URL = "…/exec";
 *  5. Check: open the URL in a browser → "Tone Fish log collector OK".
 *  When you change this code later: Deploy → Manage deployments → edit (pencil) → Version: New version →
 *  Deploy. That keeps the same URL (a "New deployment" would make a new URL).
 */
const MAX_BYTES = 200 * 1024;
const CHUNK = 45000;
const HEADER = ['receivedAt', 'playerId', 'version', 'accuracy', 'syllables', 'json'];

function doPost(e) {
  try {
    const body = e && e.postData ? e.postData.contents : '';
    const bytes = Utilities.newBlob(body || '').getBytes().length;
    if (!body || bytes > MAX_BYTES) return reply('rejected: size ' + bytes);
    let data;
    try { data = JSON.parse(body); } catch (err) { return reply('rejected: not JSON'); }
    if (!data || data.app !== 'Tone Fish' || !Array.isArray(data.log)) return reply('rejected: not a Tone Fish log');

    const id = String(data.playerId || '').replace(/[^a-z0-9]/gi, '').slice(0, 16);
    const chunks = [];
    for (let i = 0; i < body.length; i += CHUNK) chunks.push(body.slice(i, i + CHUNK));

    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const sh = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
      if (sh.getLastRow() === 0) sh.appendRow(HEADER);
      // a leading apostrophe keeps Sheets from turning text into numbers or formulas
      sh.appendRow([new Date(), id, "'" + String(data.version || ''), Number(data.accuracy) || 0,
                    Number(data.syllables) || 0].concat(chunks.map(c => "'" + c)));
    } finally {
      lock.releaseLock();
    }
    return reply('ok');
  } catch (err) {
    return reply('error: ' + err);
  }
}

function doGet() {
  return reply('Tone Fish log collector OK');
}

function reply(text) {
  return ContentService.createTextOutput(text).setMimeType(ContentService.MimeType.TEXT);
}
