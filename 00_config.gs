/******************************
 * 00_config.gs
 ******************************/
const CFG = {
  ENGINE_SHEET: "Buy_Candidates",
  TICKER_RANGE_A1: "A2:A", // Made dynamic in getEngineTickers_(), so no upper limit needed here

  OUT_SHEET: "External_Auto",
  TICKER_MAP_SHEET: "TickerMap",

  FINNHUB_BASE: "https://finnhub.io/api/v1",
  TWELVE_BASE: "https://api.twelvedata.com",

  // pacing (renamed for clarity)
  FINNHUB_BASE_SLEEP_MS: 400,
  FINNHUB_MIN_SLEEP_MS: 1000, // Raised slightly to avoid 429s

  // TwelveData credits/min pacing (raised default for free tier safety; lower if paid)
  TWELVE_SLEEP_PER_CALL_MS: 9000,
  TWELVE_SLEEP_PER_CALL_MIN_MS: 8000,

  SMA_FAST: 50,
  SMA_SLOW: 200,
};

/** External_Auto headers (append if missing; never reorder) */
const REQUIRED_HEADERS = [
  "Ticker",

  // Finnhub — recommendation trends
  "Analyst Rating",
  "Score",
  "AsOf",
  "StrongBuy",
  "Buy",
  "Hold",
  "Sell",
  "StrongSell",
  "Error",

  // Twelve — trend
  "Trend",
  "SMA50",
  "SMA200",
  "TrendAsOf",
  "TrendError",

  // kept for stability (legacy placeholders)
  "AvgTarget",
  "PrevAvgTarget",

  // repurposed revisions: Finnhub score delta vs PrevScore
  "AnalystRevisions",
  "RevisionsAsOf",
  "RevisionsError",

  // helpers
  "PrevScore",
  "ScoreDelta",

  // Momentum Pack — experimental
  "RelStr3M",
  "RelStr6M",
  "Vol3M",
  "VolRegime",
  "EarnMo",
  "EarnAsOf",
  "EarnError",
];

/** Validate config keys (call from onOpen if desired) */
function validateConfig_() {
  const required = ["ENGINE_SHEET", "OUT_SHEET", "FINNHUB_BASE", "TWELVE_BASE"];
  required.forEach((k) => {
    if (!CFG[k]) throw new Error(`CFG missing: ${k}`);
  });
}

/** Diagnostic: confirms key can be read and API is reachable */
function debugTwelveKeyAndCall_() {
  const key = getTwelveKey_();
  const masked = key ? key.slice(0, 4) + "…" + key.slice(-4) : "(missing)";
  Logger.log("Twelve key (masked): " + masked);

  if (!key) {
    Logger.log("No Twelve key set.");
    return;
  }

  const url =
    `${CFG.TWELVE_BASE}/time_series?symbol=SPY&interval=1day&outputsize=5&apikey=` +
    encodeURIComponent(key);

  const resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  Logger.log("HTTP " + resp.getResponseCode());
  Logger.log((resp.getContentText() || "").slice(0, 300));
}

/**
 * PUBLIC WRAPPERS (no trailing underscore)
 * The Apps Script editor often hides underscore-suffixed helpers from the Run dropdown.
 * These wrappers make them runnable from the dropdown without changing internal naming.
 */
function validateConfig() {
  return validateConfig_();
}

function debugTwelveKeyAndCall() {
  return debugTwelveKeyAndCall_();
}
