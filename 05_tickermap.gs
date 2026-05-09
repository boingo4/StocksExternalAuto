/******************************
 * 05_tickermap.gs
 ******************************/
function getTickerMapSheet_() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(CFG.TICKER_MAP_SHEET);

  if (!sh) {
    throw new Error(`Missing TickerMap sheet: ${CFG.TICKER_MAP_SHEET}`);
  }

  return sh;
}

function tickerMap_GetCols_(sh) {
  const header = sh
    .getRange(1, 1, 1, Math.max(1, sh.getLastColumn()))
    .getValues()[0]
    .map((v) => String(v).trim());

  const colTicker = header.indexOf("Ticker");
  const colFull = header.indexOf("FullTicker");
  const colEx = header.indexOf("Exchange");
  let colErr = header.indexOf("ExchangeError");

  if (colTicker === -1) {
    throw new Error('TickerMap must have header "Ticker"');
  }

  if (colFull === -1) {
    throw new Error('TickerMap must have header "FullTicker"');
  }

  if (colEx === -1) {
    throw new Error('TickerMap must have header "Exchange"');
  }

  // create ExchangeError if missing
  if (colErr === -1) {
    colErr = header.length;
    sh.getRange(1, colErr + 1).setValue("ExchangeError");
    SpreadsheetApp.flush();
  }

  return {
    colTicker: colTicker + 1,
    colFull: colFull + 1,
    colEx: colEx + 1,
    colErr: colErr + 1,
  };
}

/**
 * Reads TickerMap once and returns:
 * { sh, cols, idx: Map<TICKER -> { rowNumber, fullTicker, exchange }> }
 */
function tickerMap_ReadIndex_() {
  const sh = getTickerMapSheet_();
  const cols = tickerMap_GetCols_(sh);
  const lastRow = sh.getLastRow();

  if (lastRow < 2) {
    return { sh, cols, idx: new Map() };
  }

  const data = sh.getRange(2, 1, lastRow - 1, sh.getLastColumn()).getValues();
  const idx = new Map();

  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    const t = norm_(row[cols.colTicker - 1]);

    if (!t) {
      continue;
    }

    idx.set(t, {
      rowNumber: i + 2,
      fullTicker: String(row[cols.colFull - 1] || "").trim(),
      exchange: String(row[cols.colEx - 1] || "").trim(),
    });
  }

  return { sh, cols, idx };
}

/**
 * Build a resolver that caches TickerMap index once per run.
 * Returns function(ticker) -> string[] candidate API symbols.
 */
function makeApiSymbolResolver_() {
  let cached = null;

  function getCached_() {
    if (cached) {
      return cached;
    }

    try {
      cached = tickerMap_ReadIndex_();
    } catch (e) {
      cached = { idx: new Map() };
    }

    return cached;
  }

  return function apiSymbolFallbacksCached_(ticker) {
    const t = norm_(ticker);
    const out = [];

    // from TickerMap FullTicker, use symbol part (after :)
    try {
      const { idx } = getCached_();
      const info = idx.get(t);

      if (info && info.fullTicker && info.fullTicker.includes(":")) {
        const sym = norm_(info.fullTicker.split(":").pop());

        if (sym) {
          out.push(sym);
        }
      }
    } catch (_) {}

    out.push(t);

    // punctuation fallbacks
    if (t.includes(".")) {
      out.push(t.replace(/\./g, "-"));
    }

    if (t.includes(".")) {
      out.push(t.replace(/\./g, "/"));
    }

    if (/^[A-Z]{1,6}\.[A-Z]$/.test(t)) {
      out.push(t.replace(".", ""));
    }

    // de-dupe preserving order
    const seen = new Set();

    return out.filter((s) => s && !seen.has(s) && seen.add(s));
  };
}

/**
 * Add missing tickers from Buy_Candidates into TickerMap.
 */
function tickerMap_AddMissingFromEngine() {
  const ss = SpreadsheetApp.getActive();
  const tickers = getEngineTickers_();

  const sh = getTickerMapSheet_();
  const cols = tickerMap_GetCols_(sh);

  const lastRow = sh.getLastRow();

  const existing =
    lastRow >= 2
      ? sh
          .getRange(2, cols.colTicker, lastRow - 1, 1)
          .getValues()
          .flat()
          .map(norm_)
      : [];

  const set = new Set(existing.filter(Boolean));

  const toAdd = tickers.filter((t) => !set.has(t));

  if (!toAdd.length) {
    ss.toast("TickerMap already contains all engine tickers.", "OK", 5);
    return;
  }

  const startRow = sh.getLastRow() + 1;
  const rowWidth = Math.max(sh.getLastColumn(), cols.colErr);
  const blankRow = new Array(rowWidth).fill("");

  const rows = toAdd.map((t) => {
    const r = blankRow.slice();
    r[cols.colTicker - 1] = t;
    return r;
  });

  sh.getRange(startRow, 1, rows.length, rowWidth).setValues(rows);

  SpreadsheetApp.flush();

  ss.toast(
    `TickerMap: added ${toAdd.length} tickers. Run hardened fill next.`,
    "Done",
    5,
  );
}

/**
 * Hardened Finnhub fill with continuation support.
 */
function tickerMap_HardenedFill_FromFinnhub() {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  const todayKey = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
  const apiKey = getFinnhubKey_();

  const budget = makeTimeBudget_(240000);

  const sh = getTickerMapSheet_();
  const cols = tickerMap_GetCols_(sh);

  const lastRow = sh.getLastRow();

  if (lastRow < 2) {
    ss.toast("TickerMap is empty.", "OK", 5);
    return;
  }

  const data = sh.getRange(2, 1, lastRow - 1, sh.getLastColumn()).getValues();

  // Only fill rows where Exchange is blank
  const jobs = [];

  for (let i = 0; i < data.length; i++) {
    const t = norm_(data[i][cols.colTicker - 1]);
    const ex = String(data[i][cols.colEx - 1] || "").trim();

    if (!t) {
      continue;
    }

    if (ex) {
      continue;
    }

    jobs.push({ sheetRow: i + 2, ticker: t });
  }

  if (!jobs.length) {
    ss.toast("TickerMap: no blank Exchange cells to fill.", "OK", 5);
    return;
  }

  // Checkpoint/resume setup
  const CURSOR_KEY = "TICKERMAP_FILL_CURSOR";
  const SIG_KEY = "TICKERMAP_FILL_SIG";
  const sig = "hardened_fill_" + todayKey;

  let cursor = runState_LoadCursor_(CURSOR_KEY, SIG_KEY, sig);

  // Temp cell for GOOGLEFINANCE probe
  const tmpCol = sh.getLastColumn() + 1;
  const tmp = sh.getRange(1, tmpCol);

  function normalizeExchange_(raw) {
    const ex = String(raw || "")
      .trim()
      .toUpperCase();

    if (!ex) return "";
    if (ex.includes("NASDAQ")) return "NASDAQ";
    if (ex.includes("NEW YORK") || ex.includes("NYSE") || ex === "NYSE") {
      return "NYSE";
    }
    if (ex.includes("ARCA") || ex.includes("NYSEARCA")) return "NYSEARCA";
    if (ex.includes("AMEX") || ex.includes("NYSE MKT") || ex === "NYSEMKT") {
      return "NYSEMKT";
    }
    if (ex.includes("BATS") || ex.includes("CBOE")) return "BATS";
    if (ex.includes("OTC")) return "OTCMKTS";
    if (ex.includes("NYSEMKT")) return "NYSEMKT";

    return ex;
  }

  function symbolFallbacks_(t) {
    const ups = norm_(t);
    const out = [ups];

    if (ups.includes(".")) {
      out.push(ups.replace(/\./g, "-"));
    }

    if (ups.includes(".")) {
      out.push(ups.replace(/\./g, "/"));
    }

    if (/^[A-Z]{1,6}\.[A-Z]$/.test(ups)) {
      out.push(ups.replace(".", ""));
    }

    const seen = new Set();

    return out.filter((s) => s && !seen.has(s) && seen.add(s));
  }

  function fetchProfile2_(symbol) {
    const url =
      `${CFG.FINNHUB_BASE}/stock/profile2?symbol=${encodeURIComponent(symbol)}` +
      `&token=${encodeURIComponent(apiKey)}`;

    let backoffMs = 2000;

    for (let attempt = 1; attempt <= 5; attempt++) {
      try {
        const resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
        const code = resp.getResponseCode();
        const body = resp.getContentText() || "";

        if (code === 200) {
          let json = {};

          try {
            json = JSON.parse(body || "{}");
          } catch (_) {
            json = {};
          }

          return { ok: true, json };
        }

        if (code === 429) {
          safeSleep_(backoffMs, backoffMs);
          backoffMs = Math.min(backoffMs * 2, 30000);
          continue;
        }

        return { ok: false, err: `HTTP ${code}` };
      } catch (e) {
        safeSleep_(backoffMs, backoffMs);
        backoffMs = Math.min(backoffMs * 2, 30000);

        if (attempt === 5) {
          return {
            ok: false,
            err: `Fetch error: ${e && e.message ? e.message : e}`,
          };
        }
      }
    }

    return { ok: false, err: "HTTP 429 (rate limit)" };
  }

  function fetchSearch_(q) {
    const url =
      `${CFG.FINNHUB_BASE}/search?q=${encodeURIComponent(q)}` +
      `&token=${encodeURIComponent(apiKey)}`;

    try {
      const resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
      const code = resp.getResponseCode();
      const body = resp.getContentText() || "";

      if (code !== 200) {
        return { ok: false, err: `Search HTTP ${code}` };
      }

      let json = {};

      try {
        json = JSON.parse(body || "{}");
      } catch (_) {
        json = {};
      }

      const results = Array.isArray(json.result) ? json.result : [];

      return { ok: true, results };
    } catch (e) {
      return {
        ok: false,
        err: `Search fetch error: ${e && e.message ? e.message : e}`,
      };
    }
  }

  function googleFinanceWorks_(exchange, ticker) {
    const ex = String(exchange || "")
      .trim()
      .toUpperCase();

    const sym = String(ticker || "")
      .trim()
      .toUpperCase();

    if (!ex || !sym) {
      return false;
    }

    try {
      tmp.setFormula(`=IFERROR(GOOGLEFINANCE("${ex}:${sym}","price"),"")`);

      SpreadsheetApp.flush();

      const v = tmp.getValue();

      tmp.clearContent();

      return v !== "" && v !== null && !isNaN(Number(v));
    } catch (_) {
      try {
        tmp.clearContent();
      } catch (__) {}

      return false;
    }
  }

  function googleFinanceProbe_(ticker) {
    const symCandidates = symbolFallbacks_(ticker);

    const exCandidates = [
      "NASDAQ",
      "NYSE",
      "NYSEARCA",
      "BATS",
      "OTCMKTS",
      "NYSEMKT",
    ];

    for (const sym of symCandidates) {
      for (const ex of exCandidates) {
        if (googleFinanceWorks_(ex, sym)) {
          return { exchange: ex, symbol: sym };
        }
      }
    }

    return { exchange: "", symbol: "" };
  }

  for (let k = cursor; k < jobs.length; k++) {
    const job = jobs[k];

    if (!budget.hasTimeLeft(15000)) {
      runState_SaveCursor_(CURSOR_KEY, SIG_KEY, sig, k);

      scheduleTickerMapFillContinuation_();

      ss.toast(
        `TickerMap fill paused at ${k}/${jobs.length}. Auto-resume scheduled.`,
        "Paused",
        6,
      );

      return;
    }

    if (k % 20 === 0) {
      ss.toast(`TickerMap fill: ${k}/${jobs.length}`, "Running", 3);
    }

    let exNorm = "";
    let errMsg = "";

    // 1) profile2
    for (const sym of symbolFallbacks_(job.ticker)) {
      const res = fetchProfile2_(sym);

      if (!res.ok) {
        errMsg = res.err || "Fetch failed";
        continue;
      }

      exNorm = normalizeExchange_(res.json.exchange);

      if (exNorm) {
        errMsg = "";
        break;
      }

      errMsg = `Unsupported exchange: ${String(res.json.exchange || "")}`;
    }

    // 2) search
    if (!exNorm) {
      const srch = fetchSearch_(job.ticker);

      if (srch.ok && srch.results.length) {
        const exact = srch.results.find(
          (r) => String(r.symbol || "").toUpperCase() === job.ticker,
        );

        const pick = exact || srch.results[0];

        const primary =
          pick.primaryExch || pick.primaryExchange || pick.exchange || "";

        const ex2 = normalizeExchange_(primary);

        if (ex2) {
          exNorm = ex2;
          errMsg = "";
        } else {
          errMsg = `Unsupported exchange (search): ${String(primary || "")}`;
        }
      } else {
        errMsg = srch.err || "Search failed";
      }
    }

    // 3) GOOGLEFINANCE probe
    let gf = { exchange: "", symbol: "" };

    if (!exNorm) {
      gf = googleFinanceProbe_(job.ticker);

      if (gf.exchange) {
        exNorm = gf.exchange;
        errMsg = "";
      }
    }

    // 4) verify chosen exchange against GOOGLEFINANCE
    if (exNorm && !googleFinanceWorks_(exNorm, job.ticker)) {
      if (!gf.exchange) {
        gf = googleFinanceProbe_(job.ticker);
      }

      if (gf.exchange) {
        exNorm = gf.exchange;
        errMsg = "";
      } else {
        errMsg = `Exchange fails GOOGLEFINANCE: ${exNorm}`;
        exNorm = "";
      }
    }

    // WRITE ONLY Exchange + Error
    if (exNorm) {
      sh.getRange(job.sheetRow, cols.colEx).setValue(exNorm);
      sh.getRange(job.sheetRow, cols.colErr).setValue("");
    } else {
      sh.getRange(job.sheetRow, cols.colErr).setValue(errMsg || "Unresolved");
    }

    safeSleep_(CFG.FINNHUB_BASE_SLEEP_MS, CFG.FINNHUB_MIN_SLEEP_MS);
  }

  try {
    tmp.clearContent();
  } catch (_) {}

  runState_ClearCursor_(CURSOR_KEY, SIG_KEY);

  ss.toast("TickerMap fill complete.", "Done", 5);
}

function tickerMap_ReverifyAndRepair_Exchange() {
  const ss = SpreadsheetApp.getActive();
  const sh = getTickerMapSheet_();
  const cols = tickerMap_GetCols_(sh);

  const lastRow = sh.getLastRow();

  if (lastRow < 2) {
    ss.toast("TickerMap is empty.", "OK", 5);
    return;
  }

  const data = sh.getRange(2, 1, lastRow - 1, sh.getLastColumn()).getValues();

  const tmpCol = sh.getLastColumn() + 1;
  const tmp = sh.getRange(1, tmpCol);

  function symbolFallbacks_(ticker) {
    const t = String(ticker || "")
      .trim()
      .toUpperCase();

    const out = [t];

    if (t.includes(".")) out.push(t.replace(/\./g, "-"));
    if (t.includes(".")) out.push(t.replace(/\./g, "/"));
    if (/^[A-Z]{1,6}\.[A-Z]$/.test(t)) out.push(t.replace(".", ""));

    const seen = new Set();

    return out.filter((s) => s && !seen.has(s) && seen.add(s));
  }

  function googleFinanceWorks_(exchange, ticker) {
    const ex = String(exchange || "")
      .trim()
      .toUpperCase();

    const sym = String(ticker || "")
      .trim()
      .toUpperCase();

    if (!ex || !sym) return false;

    try {
      tmp.setFormula(`=IFERROR(GOOGLEFINANCE("${ex}:${sym}","price"),"")`);

      SpreadsheetApp.flush();

      const v = tmp.getValue();

      tmp.clearContent();

      return v !== "" && v !== null && !isNaN(Number(v));
    } catch (_) {
      try {
        tmp.clearContent();
      } catch (__) {}

      return false;
    }
  }

  function googleFinanceProbe_(ticker) {
    const symCandidates = symbolFallbacks_(ticker);

    const exCandidates = [
      "NASDAQ",
      "NYSE",
      "NYSEARCA",
      "BATS",
      "OTCMKTS",
      "NYSEMKT",
    ];

    for (const sym of symCandidates) {
      for (const ex of exCandidates) {
        if (googleFinanceWorks_(ex, sym)) {
          return { exchange: ex, symbol: sym };
        }
      }
    }

    return { exchange: "", symbol: "" };
  }

  let fixed = 0;
  let checked = 0;

  for (let i = 0; i < data.length; i++) {
    const sheetRow = i + 2;
    const ticker = norm_(data[i][cols.colTicker - 1]);

    if (!ticker) {
      continue;
    }

    const ex = String(data[i][cols.colEx - 1] || "")
      .trim()
      .toUpperCase();

    const full = String(data[i][cols.colFull - 1] || "").trim();

    let sym = ticker;

    if (full.includes(":")) {
      sym = full.split(":").pop().trim().toUpperCase();
    }

    if (!ex) {
      continue;
    }

    checked++;

    if (checked % 25 === 0) {
      ss.toast(`TickerMap re-verify: ${checked}`, "Running", 3);
    }

    if (googleFinanceWorks_(ex, sym)) {
      sh.getRange(sheetRow, cols.colErr).setValue("");
      continue;
    }

    const probe = googleFinanceProbe_(sym);

    if (probe.exchange) {
      sh.getRange(sheetRow, cols.colEx).setValue(probe.exchange);

      sh.getRange(sheetRow, cols.colErr).setValue(
        `Repaired: ${ex} -> ${probe.exchange}`,
      );

      fixed++;
    } else {
      sh.getRange(sheetRow, cols.colErr).setValue(
        `GF verify failed for ${ex}:${sym}`,
      );
    }

    safeSleep_(1200, 1200);
  }

  try {
    tmp.clearContent();
  } catch (_) {}

  ss.toast(
    `TickerMap re-verify complete. Checked ${checked}, fixed ${fixed}.`,
    "Done",
    6,
  );
}

/**
 * Auto-resume wrapper for continuation trigger.
 */
function autoResumeTickerMapFill_() {
  tickerMap_HardenedFill_FromFinnhub();
}

/**
 * Schedule continuation trigger for TickerMap fill.
 */
function scheduleTickerMapFillContinuation_() {
  const fn = "autoResumeTickerMapFill_";

  // Remove existing pending triggers for same function
  ScriptApp.getProjectTriggers()
    .filter((t) => t.getHandlerFunction() === fn)
    .forEach((t) => ScriptApp.deleteTrigger(t));

  // Schedule restart
  ScriptApp.newTrigger(fn)
    .timeBased()
    .after(125000)
    .create();
}