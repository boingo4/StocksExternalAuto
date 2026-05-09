/******************************
 * 02_keys_and_helpers.gs
 ******************************/

function setFinnhubApiKey_() {
  const ui = SpreadsheetApp.getUi();

  const resp = ui.prompt(
    "Finnhub API Key",
    "Enter your Finnhub API key:",
    ui.ButtonSet.OK_CANCEL,
  );

  if (resp.getSelectedButton() !== ui.Button.OK) {
    return;
  }

  const trimmed = resp.getResponseText().trim();

  if (trimmed.length < 8) {
    ui.alert(
      "Warning",
      "API key looks too short. Saved anyway.",
      ui.ButtonSet.OK,
    );
  }

  PropertiesService.getDocumentProperties().setProperty(
    "FINNHUB_API_KEY",
    trimmed,
  );

  ui.alert("Saved FINNHUB_API_KEY.");
}

function setTwelveDataApiKey_() {
  const ui = SpreadsheetApp.getUi();

  const resp = ui.prompt(
    "Twelve Data API Key",
    "Enter your Twelve Data API key:",
    ui.ButtonSet.OK_CANCEL,
  );

  if (resp.getSelectedButton() !== ui.Button.OK) {
    return;
  }

  const trimmed = resp.getResponseText().trim();

  if (trimmed.length < 8) {
    ui.alert(
      "Warning",
      "API key looks too short. Saved anyway.",
      ui.ButtonSet.OK,
    );
  }

  PropertiesService.getDocumentProperties().setProperty(
    "TWELVE_API_KEY",
    trimmed,
  );

  ui.alert("Saved TWELVE_API_KEY.");
}

function getFinnhubKey_() {
  const key =
    PropertiesService.getDocumentProperties().getProperty("FINNHUB_API_KEY");

  if (!key) {
    throw new Error(
      "Missing FINNHUB_API_KEY. Use menu: External Auto → Set Finnhub API Key",
    );
  }

  return key.trim();
}

function getTwelveKey_() {
  const key =
    PropertiesService.getDocumentProperties().getProperty("TWELVE_API_KEY");

  if (!key) {
    throw new Error(
      "Missing TWELVE_API_KEY. Use menu: External Auto → Set Twelve Data API Key",
    );
  }

  return key.trim();
}

/** ===========================
 * SMALL HELPERS
 * =========================== */

/**
 * Normalize value to uppercase trimmed string.
 * @param {any} v - Value to normalize
 * @returns {string}
 */
function norm_(v) {
  return String(v || "")
    .trim()
    .toUpperCase();
}

/**
 * Sleep with a minimum floor.
 * Intended only for short pacing delays.
 * Long blocking sleeps should be avoided in continuation-based workflows.
 *
 * @param {number} ms - Requested sleep ms
 * @param {number} minMs - Minimum sleep ms
 */
function safeSleep_(ms, minMs) {
  const m = Math.max(Number(ms ?? 0), Number(minMs ?? 0));

  // Warn if a long blocking sleep is requested.
  if (m > 15000) {
    Logger.log(`Warning: unusually long sleep requested (${m} ms)`);
  }

  if (m > 0) {
    Utilities.sleep(m);
  }
}

/**
 * Date to yyyy-MM-dd key.
 * @param {Date|string} d - Date input
 * @param {string} tz - Timezone
 * @returns {string}
 */
function dateKey_(d, tz) {
  if (!d) {
    return "";
  }

  const dt = d instanceof Date ? d : new Date(d);

  if (isNaN(dt.getTime())) {
    return "";
  }

  const safeTz =
    tz ||
    SpreadsheetApp.getActive().getSpreadsheetTimeZone() ||
    "America/Los_Angeles";

  return Utilities.formatDate(dt, safeTz, "yyyy-MM-dd");
}

/** IMPORTANT: avoids Number("") === 0 bug */
function toNumOrNaN_(v) {
  if (v === "" || v === null || typeof v === "undefined") {
    return NaN;
  }

  const n = Number(v);

  return Number.isFinite(n) ? n : NaN;
}

function chunk_(arr, size) {
  if (!Array.isArray(arr) || size <= 0) {
    return [];
  }

  const out = [];

  for (let i = 0; i < arr.length; i += size) {
    out.push(arr.slice(i, i + size));
  }

  return out;
}