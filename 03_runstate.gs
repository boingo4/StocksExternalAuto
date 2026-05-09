/******************************
 * 03_runstate.gs
 * Checkpoint/resume cursor store using DocumentProperties (per-spreadsheet)
 ******************************/

/**
 * Loads or initializes a cursor value.
 * Resets to 0 if signature has changed.
 *
 * @param {string} cursorKey - Document property key for cursor position
 * @param {string} sigKey - Document property key for signature
 * @param {string} sig - Current operation signature
 * @returns {number} Cursor value (always ≥ 0)
 */
function runState_LoadCursor_(cursorKey, sigKey, sig) {
  const props = PropertiesService.getDocumentProperties();

  const priorSig = props.getProperty(sigKey) || "";

  let cursor = Number(props.getProperty(cursorKey) || "0");

  // Signature changed → reset cursor
  if (priorSig !== String(sig || "")) {
    cursor = 0;

    props.setProperty(sigKey, String(sig || ""));
    props.setProperty(cursorKey, "0");
  }

  if (!Number.isFinite(cursor) || cursor < 0) {
    cursor = 0;
  }

  return cursor;
}

/**
 * Saves current cursor position and signature.
 *
 * @param {string} cursorKey
 * @param {string} sigKey
 * @param {string} sig
 * @param {number} cursor - integer ≥ 0
 */
function runState_SaveCursor_(cursorKey, sigKey, sig, cursor) {
  const props = PropertiesService.getDocumentProperties();

  const safeCursor =
    Number.isFinite(cursor) && cursor >= 0
      ? Math.floor(cursor)
      : 0;

  props.setProperty(sigKey, String(sig || ""));
  props.setProperty(cursorKey, String(safeCursor));
}

/**
 * Clears both cursor and signature.
 * Call when a job fully completes.
 *
 * @param {string} cursorKey
 * @param {string} sigKey
 */
function runState_ClearCursor_(cursorKey, sigKey) {
  const props = PropertiesService.getDocumentProperties();

  props.deleteProperty(cursorKey);
  props.deleteProperty(sigKey);
}

/**
 * Convenience:
 * Reset all External Auto cursors in this spreadsheet.
 *
 * Useful when restarting paused jobs from scratch.
 */
function runState_ResetAllExternalAutoCursors_() {
  const keys = [
    // Trend
    "TWELVE_TREND_CURSOR",
    "TWELVE_TREND_CURSOR_SIG",

    // Finnhub Analyst Ratings
    "FINNHUB_ANALYST_CURSOR",
    "FINNHUB_ANALYST_SIG",

    // Score Delta
    "SCORE_DELTA_CURSOR",
    "SCORE_DELTA_SIG",

    // Momentum RS/Vol
    "MOMENTUM_RSVOL_CURSOR",
    "MOMENTUM_RSVOL_SIG",
    "MOMENTUM_RSVOL_CURSOR_ACTIVE",
    "MOMENTUM_RSVOL_SIG_ACTIVE",

    // Momentum Earnings
    "MOMENTUM_EARN_CURSOR",
    "MOMENTUM_EARN_SIG",
    "MOMENTUM_EARN_CURSOR_ACTIVE",
    "MOMENTUM_EARN_SIG_ACTIVE",
  ];

  const props = PropertiesService.getDocumentProperties();

  props.deleteProperties(keys);

  SpreadsheetApp.getActive().toast(
    "All External Auto cursors reset.",
    "Reset",
    6,
  );
}

/**
 * Tiny diagnostic helper
 */
function __testRunstateVisible() {
  SpreadsheetApp.getActive().toast(
    "Runstate file is executable",
    "OK",
    3,
  );
}