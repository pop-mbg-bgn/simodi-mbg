/*
 * SIMODI-MBG - PATCH BACKEND SINKRONISASI
 * Tempel fungsi-fungsi di bawah ini ke Code.gs yang sudah ada.
 * Jangan menghapus fungsi BAST lama.
 */

const APP_STATE_SHEET_NAME = "APP_STATE";

/**
 * Panggil di awal blok try pada doGet(e), SEBELUM kode doGet lama membaca Sheet1:
 *
 * if (e && e.parameter && e.parameter.action === "load_state") {
 *   return handleLoadAppState(e);
 * }
 *
 * Tambahkan ke cabang doPost yang memproses parameter e.parameter.payload:
 *
 * const data = JSON.parse(e.parameter.payload);
 * if (data && data.action === "save_state") {
 *   const result = handleSaveAppState(data);
 *   return buildAppStateIframeReply(data, result);
 * }
 * // Setelah itu biarkan alur penyimpanan BAST lama berjalan seperti semula.
 */

function getAppStateSheet_() {
  const ss = getSpreadsheet();
  let sh = ss.getSheetByName(APP_STATE_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(APP_STATE_SHEET_NAME);
    sh.getRange(1, 1, 1, 3).setValues([["Kunci", "Nilai", "Waktu Update"]]);
  }
  return sh;
}

function handleLoadAppState(e) {
  try {
    const sh = getAppStateSheet_();
    const last = sh.getLastRow();
    const state = {};
    if (last >= 2) {
      const rows = sh.getRange(2, 1, last - 1, 2).getValues();
      rows.forEach(row => {
        const key = String(row[0] || "");
        if (key) state[key] = String(row[1] == null ? "" : row[1]);
      });
    }
    const result = { ok: true, state: state };
    const callback = e && e.parameter ? String(e.parameter.callback || "") : "";
    if (callback) {
      if (!/^[A-Za-z_$][0-9A-Za-z_$\.]*$/.test(callback)) {
        return ContentService.createTextOutput("/* invalid callback */")
          .setMimeType(ContentService.MimeType.JAVASCRIPT);
      }
      return ContentService.createTextOutput(callback + "(" + JSON.stringify(result) + ");")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    const result = { ok: false, message: String(err), state: {} };
    const callback = e && e.parameter ? String(e.parameter.callback || "") : "";
    if (callback && /^[A-Za-z_$][0-9A-Za-z_$\.]*$/.test(callback)) {
      return ContentService.createTextOutput(callback + "(" + JSON.stringify(result) + ");")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function handleSaveAppState(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const changes = payload && payload.changes && typeof payload.changes === "object"
      ? payload.changes : {};
    const sh = getAppStateSheet_();
    const current = {};
    const last = sh.getLastRow();
    if (last >= 2) {
      sh.getRange(2, 1, last - 1, 2).getValues().forEach(row => {
        const key = String(row[0] || "");
        if (key) current[key] = String(row[1] == null ? "" : row[1]);
      });
    }
    Object.keys(changes).forEach(key => {
      if (!/^(dataSekolahRekapPorsi|sppgSettings|sppgCompletedDates|nomorBerkasOtomatis|liburSekolah_|liburKhususSekolah_|menuHarian_)/.test(key)) return;
      const value = String(changes[key] == null ? "" : changes[key]);
      if (value.length > 45000) {
        throw new Error("Data '" + key + "' terlalu besar untuk satu sel Google Sheets (maksimal 45.000 karakter).");
      }
      current[key] = value;
    });
    const keys = Object.keys(current).sort();
    const now = new Date();
    const output = [["Kunci", "Nilai", "Waktu Update"]];
    keys.forEach(key => output.push([key, current[key], now]));
    sh.clearContents();
    sh.getRange(1, 1, output.length, 3).setValues(output);
    return { ok: true, count: keys.length };
  } catch (err) {
    return { ok: false, message: String(err) };
  } finally {
    lock.releaseLock();
  }
}

function buildAppStateIframeReply(payload, result) {
  const reply = {
    type: "SIMODI_STATE_SAVE",
    requestId: String(payload && payload.requestId || ""),
    ok: !!(result && result.ok),
    message: result && result.message ? String(result.message) : ""
  };
  const json = JSON.stringify(reply).replace(/</g, "\\u003c");
  return HtmlService.createHtmlOutput(
    "<!doctype html><html><body><script>window.parent.postMessage(" +
    json + ", '*');</script></body></html>"
  );
}
