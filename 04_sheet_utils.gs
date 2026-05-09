/******************************
 * 04_sheet_utils.gs
 ******************************/

function ensureOutSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(CFG.OUT_SHEET);
  if (!sh) sh = ss.insertSheet(CFG.OUT_SHEET);

  const mustHaveHeaders = Array.from(
    new Set([...(REQUIRED_HEADERS || []), "RefreshStatus"]),
  );

  const lastCol = Math.max(sh.getLastColumn(), mustHaveHeaders.length, 1);
  const existing = sh
    .getRange(1, 1, 1, lastCol)
    .getValues()[0]
    .map((h) => String(h || "").trim());

  const isBlank = existing.every((h) => !h);
  if (isBlank) {
    sh.getRange(1, 1, 1, mustHaveHeaders.length).setValues([mustHaveHeaders]);
    SpreadsheetApp.flush();
    return sh;
  }

  // append missing headers at end (never reorder)
  let nextCol = sh.getLastColumn() + 1;
  for (const h of mustHaveHeaders) {
    if (!existing.includes(h)) {
      sh.getRange(1, nextCol).setValue(h);
      existing.push(h);
      nextCol++;
    }
  }

  SpreadsheetApp.flush();
  return sh;
}

function getHeaderColMap_(sh) {
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const map = new Map();
  for (let c = 0; c < headers.length; c++) {
    const name = String(headers[c] || "").trim();
    if (name) {
      if (map.has(name)) Logger.log(`Warning: duplicate header "${name}"`);
      map.set(name, c + 1);
    }
  }
  return map;
}

function getEngineTickers_() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(CFG.ENGINE_SHEET);
  if (!sh) throw new Error(`Missing engine sheet: ${CFG.ENGINE_SHEET}`);

  const lastRow = sh.getLastRow();
  const range = lastRow >= 2 ? `A2:A${lastRow}` : "A2:A";
  const vals = sh.getRange(range).getValues().flat().map(norm_).filter(Boolean);

  // preserve order, de-dupe
  const seen = new Set();
  const out = [];
  for (const t of vals) {
    if (!seen.has(t)) {
      seen.add(t);
      out.push(t);
    }
  }
  return out;
}

/** ===========================
 * External_Auto row sync
 * =========================== */
function syncExternalRowsFromEngine() {
  return rebuildExternalAuto_Full_();
}

/** ===========================
 * Active-buy / source sheet helpers
 * =========================== */

function getSheetCaseInsensitive_(ss, name) {
  const target = String(name || "")
    .trim()
    .toLowerCase();
  const sheets = ss.getSheets();
  for (const sh of sheets) {
    if (
      String(sh.getName() || "")
        .trim()
        .toLowerCase() === target
    ) {
      return sh;
    }
  }
  return null;
}

function getFirstMatchingSheet_(ss, names) {
  for (const name of names || []) {
    const sh = ss.getSheetByName(name) || getSheetCaseInsensitive_(ss, name);
    if (sh) return sh;
  }
  return null;
}

function isLikelyTicker_(s) {
  const t = norm_(s);
  if (!t) return false;
  // allow letters, digits, dot, dash, slash (e.g., ATZA.F, BRK.B variants)
  return /^[A-Z0-9][A-Z0-9.\-\/]{0,20}$/.test(t);
}

function findHeaderCol_(headerRow, predicates) {
  for (let i = 0; i < headerRow.length; i++) {
    const h = String(headerRow[i] || "")
      .trim()
      .toLowerCase();
    if (!h) continue;
    for (const p of predicates) {
      if (p(h)) return i + 1; // 1-based
    }
  }
  return 0;
}

function uniqueOrdered_(arr) {
  const seen = new Set();
  const out = [];
  for (const v of arr || []) {
    const x = norm_(v);
    if (!x || seen.has(x)) continue;
    seen.add(x);
    out.push(x);
  }
  return out;
}

function unionOrdered_(...lists) {
  const seen = new Set();
  const out = [];
  for (const list of lists) {
    for (const raw of list || []) {
      const t = norm_(raw);
      if (!t || seen.has(t)) continue;
      seen.add(t);
      out.push(t);
    }
  }
  return out;
}

/**
 * Strictly parse rec dates. Supports:
 * - Date objects
 * - ISO 8601: 2025-12-30T18:00:00Z (and offsets/millis)
 * - yyyy-mm-dd
 * - mm/dd/yyyy
 * - fallback Date.parse for common text formats
 */
function parseRecDateStrict_(v) {
  if (!v) return null;

  if (v instanceof Date && !isNaN(v.getTime())) return v;

  const s = String(v).trim();
  if (!s) return null;

  // ISO 8601
  if (
    /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(\.\d+)?(Z|[+\-]\d{2}:\d{2})$/.test(s)
  ) {
    const d = new Date(s);
    return isNaN(d.getTime()) ? null : d;
  }

  // yyyy-mm-dd
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (m) {
    const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
    return isNaN(d.getTime()) ? null : d;
  }

  // mm/dd/yyyy
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) {
    const d = new Date(Number(m[3]), Number(m[1]) - 1, Number(m[2]));
    return isNaN(d.getTime()) ? null : d;
  }

  const t = Date.parse(s);
  if (!isNaN(t)) return new Date(t);

  return null;
}

function getTickersFromSheetGeneric_(sh, opts) {
  if (!sh) return [];

  const lastRow = sh.getLastRow();
  const lastCol = sh.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return [];

  const header = sh.getRange(1, 1, 1, lastCol).getValues()[0];

  const tickerColByHeader = findHeaderCol_(header, [
    (h) => h === "ticker",
    (h) => h === "symbol",
    (h) => h.includes("ticker"),
    (h) => h.includes("symbol"),
  ]);

  let tickerCol = tickerColByHeader || opts.defaultTickerCol || 1;
  tickerCol = Math.min(Math.max(1, tickerCol), lastCol);

  const maxCol = Math.max(tickerCol, 2);
  const data = sh
    .getRange(2, 1, lastRow - 1, Math.min(maxCol, lastCol))
    .getValues();

  const out = [];
  for (const row of data) {
    let t = norm_(row[tickerCol - 1]);

    if (!t) {
      const altCol = tickerCol === 1 ? 2 : 1;
      if (altCol <= row.length) t = norm_(row[altCol - 1]);
    }

    if (!isLikelyTicker_(t)) continue;
    out.push(t);
  }

  return uniqueOrdered_(out);
}

function getTickersFromNamedSheets_(sheetNames, defaultTickerCol) {
  const ss = SpreadsheetApp.getActive();
  const out = [];

  for (const name of sheetNames || []) {
    const sh = ss.getSheetByName(name) || getSheetCaseInsensitive_(ss, name);
    if (!sh) {
      Logger.log(`Warning: Sheet "${name}" not found — skipping`);
      continue;
    }
    out.push(...getTickersFromSheetGeneric_(sh, { defaultTickerCol }));
  }

  return uniqueOrdered_(out);
}

function getNewRecsByAge_() {
  const ss = SpreadsheetApp.getActive();
  const sh =
    ss.getSheetByName("newrecs") || getSheetCaseInsensitive_(ss, "newrecs");

  if (!sh) {
    Logger.log('Warning: Sheet "newrecs" not found — skipping');
    return { under1Year: [], over1Year: [] };
  }

  const lastRow = sh.getLastRow();
  const lastCol = sh.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return { under1Year: [], over1Year: [] };

  const header = sh.getRange(1, 1, 1, lastCol).getValues()[0];

  const tickerColByHeader = findHeaderCol_(header, [
    (h) => h === "ticker",
    (h) => h === "symbol",
    (h) => h.includes("ticker"),
    (h) => h.includes("symbol"),
  ]);

  const recDateColByHeader = findHeaderCol_(header, [
    (h) => h.includes("rec") && h.includes("date"),
    (h) => h.includes("recommend") && h.includes("date"),
    (h) => h === "date",
    (h) => h.endsWith("date"),
    (h) => h.includes("date"),
  ]);

  let tickerCol = tickerColByHeader || 1; // default A
  let dateCol = recDateColByHeader || 4; // default D

  tickerCol = Math.min(Math.max(1, tickerCol), lastCol);
  dateCol = Math.min(Math.max(1, dateCol), lastCol);

  const maxCol = Math.max(tickerCol, dateCol, 2);
  const data = sh
    .getRange(2, 1, lastRow - 1, Math.min(maxCol, lastCol))
    .getValues();

  const oneYearAgo = new Date();
  oneYearAgo.setFullYear(oneYearAgo.getFullYear() - 1);

  const under = [];
  const over = [];

  for (const row of data) {
    let t = norm_(row[tickerCol - 1]);

    if (!t) {
      const altCol = tickerCol === 1 ? 2 : 1;
      if (altCol <= row.length) t = norm_(row[altCol - 1]);
    }

    if (!isLikelyTicker_(t)) continue;

    const dv = dateCol <= row.length ? row[dateCol - 1] : "";
    const recDate = parseRecDateStrict_(dv);

    // Unparseable/missing rec dates are excluded from both buckets.
    if (!recDate) continue;

    if (recDate < oneYearAgo) over.push(t);
    else under.push(t);
  }

  return {
    under1Year: uniqueOrdered_(under),
    over1Year: uniqueOrdered_(over),
  };
}

function getRefreshKeepTickerUniverse_() {
  const etfs = getTickersFromNamedSheets_(["etfs"], 2);
  const foundational = getTickersFromNamedSheets_(["foundational"], 2);
  const topRanked = getTickersFromNamedSheets_(["topranked"], 2);

  const newRecs = getNewRecsByAge_();

  const holdList = getTickersFromNamedSheets_(
    ["hold", "hold_list", "holdlist", "hold list"],
    1,
  );

  const refreshTickers = unionOrdered_(
    etfs,
    topRanked,
    foundational,
    newRecs.under1Year,
  );

  const keepCandidates = unionOrdered_(holdList, newRecs.over1Year);
  const refreshSet = new Set(refreshTickers);

  // Priority rule: REFRESH wins over KEEP
  const keepTickers = keepCandidates.filter((t) => !refreshSet.has(t));

  return {
    refreshTickers,
    keepTickers,
    debug: {
      etfs,
      foundational,
      topRanked,
      newRecsUnder1Year: newRecs.under1Year,
      newRecsOver1Year: newRecs.over1Year,
      holdList,
    },
  };
}

/** ===========================
 * Active-buy tickers (REFRESH universe)
 * =========================== */

/**
 * Gets tickers only from the active Motley Fool buy lists:
 * - etfs, foundational, topranked, newrecs under 1 year
 *
 * @returns {string[]} Unique normalized REFRESH tickers
 */
function getActiveBuyTickers_() {
  return getRefreshKeepTickerUniverse_().refreshTickers.slice();
}

function getEtfTickerSet_() {
  return new Set(getTickersFromNamedSheets_(["etfs"], 2));
}

function isEtfTicker_(ticker, etfSet) {
  const t = norm_(ticker);
  if (!t) return false;

  const set = etfSet || getEtfTickerSet_();
  return set.has(t);
}

function syncActiveBuyRowsToExternalAuto() {
  return rebuildExternalAuto_Full_();
}

function debugActiveBuySync_() {
  const ss = SpreadsheetApp.getActive();
  const out = ensureOutSheet_();
  const cols = getHeaderColMap_(out);

  const cTicker = cols.get("Ticker");
  const cStatus = cols.get("RefreshStatus");
  const lastRow = out.getLastRow();
  const lastCol = out.getLastColumn();

  const universe = getRefreshKeepTickerUniverse_();

  const start = Math.max(2, lastRow - 20);
  const existingTail =
    lastRow >= 2 && cTicker
      ? out
          .getRange(start, cTicker, lastRow - start + 1, 1)
          .getValues()
          .flat()
      : [];

  SpreadsheetApp.getUi().alert(
    [
      `External_Auto sheet: ${out.getName()}`,
      `LastRow=${lastRow}, LastCol=${lastCol}`,
      `Ticker column index = ${cTicker || "NOT FOUND"}`,
      `RefreshStatus column index = ${cStatus || "NOT FOUND"}`,
      `REFRESH tickers found = ${universe.refreshTickers.length}`,
      `KEEP tickers found = ${universe.keepTickers.length}`,
      "",
      "Last ~20 values in External_Auto Ticker column:",
      existingTail.map((v) => String(v || "")).join("\n") || "(none / blank)",
    ].join("\n"),
  );
}

/**
 * FULL REBUILD:
 * - Rebuilds External_Auto from current sheet truth every run
 * - REFRESH = ETFs + Top_Ranked + Foundational + New_Recs_Under_1_Year
 * - KEEP    = Hold_List + New_Recs_Over_1_Year
 * - REMOVE  = everything else (not written at all)
 *
 * Priority:
 * - REFRESH wins over KEEP
 *
 * History preservation:
 * - Existing External_Auto rows are read into a ticker map
 * - Matching tickers carry forward their prior row values by ticker
 * - RefreshStatus is overwritten each rebuild
 */
function rebuildExternalAuto_Full_() {
  const ss = SpreadsheetApp.getActive();
  const out = ensureOutSheet_();
  let cols = getHeaderColMap_(out);

  const cTicker = cols.get("Ticker");
  if (!cTicker) throw new Error('External_Auto missing "Ticker" header');

  let cStatus = cols.get("RefreshStatus");
  if (!cStatus) {
    cStatus = out.getLastColumn() + 1;
    out.getRange(1, cStatus).setValue("RefreshStatus");
    SpreadsheetApp.flush();
    cols = getHeaderColMap_(out);
  }

  const width = out.getLastColumn();
  const lastRow = out.getLastRow();

  const formulaDrivenHeaders = [
    "StarsAuto",
    "ValuationAuto",
    "RiskAuto",
  ];

  // Preserve row-2 formulas before wiping
  const row2Formulas =
    lastRow >= 2 ? out.getRange(2, 1, 1, width).getFormulas()[0] : [];

  if (row2Formulas.length) {
    row2Formulas[cTicker - 1] = "";
    row2Formulas[cStatus - 1] = "";
  }

  // Read existing rows for history carry-forward by ticker
  const existingData =
    lastRow >= 2 ? out.getRange(2, 1, lastRow - 1, width).getValues() : [];

  const existingMap = new Map();
  for (let i = 0; i < existingData.length; i++) {
    const row = existingData[i];
    const t = norm_(row[cTicker - 1]);
    if (!t) continue;
    if (!existingMap.has(t)) existingMap.set(t, row);
  }

  // Build fresh truth
  const universe = getRefreshKeepTickerUniverse_();
  const refreshTickers = universe.refreshTickers;
  const keepTickers = universe.keepTickers;

  const finalRowsMeta = [
    ...refreshTickers.map((t) => ({ ticker: t, status: "REFRESH" })),
    ...keepTickers.map((t) => ({ ticker: t, status: "KEEP" })),
  ];

  if (!finalRowsMeta.length) {
    if (lastRow >= 2) {
      out.getRange(2, 1, lastRow - 1, width).clearContent();
    }
    SpreadsheetApp.flush();
    ss.toast("External_Auto rebuilt: 0 tickers.", "Done", 5);
    return;
  }

  // Wipe everything below row 1
  if (lastRow >= 2) {
    out.getRange(2, 1, lastRow - 1, width).clearContent();
  }

  const blankRow = new Array(width).fill("");

  const rows = finalRowsMeta.map((meta) => {
    const prior = existingMap.get(meta.ticker);
    const r = prior ? prior.slice(0, width) : blankRow.slice();

    while (r.length < width) r.push("");
    if (r.length > width) r.length = width;

    r[cTicker - 1] = meta.ticker;
    r[cStatus - 1] = meta.status;

    // Never write values into ARRAYFORMULA-driven columns.
    for (const header of formulaDrivenHeaders) {
      const col = cols.get(header);
      if (col) r[col - 1] = "";
    }

    return r;
  });

  out.getRange(2, 1, rows.length, width).setValues(rows);

  // Restore preserved row-2 formulas only where formulas actually exist
  if (row2Formulas.length) {
    for (let c = 0; c < row2Formulas.length; c++) {
      const formula = row2Formulas[c];

      if (formula && String(formula).trim()) {
        out.getRange(2, c + 1).setFormula(formula);
      }
    }

  // Re-write Ticker + RefreshStatus after formulas are restored
  out
    .getRange(2, cTicker, rows.length, 1)
    .setValues(finalRowsMeta.map((x) => [x.ticker]));

  out
    .getRange(2, cStatus, rows.length, 1)
    .setValues(finalRowsMeta.map((x) => [x.status]));
}

  // Critical: clear spill area under ARRAYFORMULA columns after all writes.
  for (const header of formulaDrivenHeaders) {
    const col = cols.get(header);
    if (col && rows.length > 1) {
      out.getRange(3, col, rows.length - 1, 1).clearContent();
    }
  }

  SpreadsheetApp.flush();

  ss.toast(
    `Rebuilt External_Auto: ${rows.length} tickers (${refreshTickers.length} REFRESH, ${keepTickers.length} KEEP).`,
    "Done",
    6,
  );
}

/**
 * Legacy name retained for compatibility.
 */
function rebuildExternalAuto_FromActiveBuy_() {
  return rebuildExternalAuto_Full_();
}

function externalAuto_TrimTrailingBlankRows_() {
  const ss = SpreadsheetApp.getActive();
  const sh = ensureOutSheet_();
  const cols = getHeaderColMap_(sh);
  const cTicker = cols.get("Ticker");
  if (!cTicker) throw new Error('External_Auto missing "Ticker" header');

  const lastRow = sh.getLastRow();
  if (lastRow < 2) return;

  const tickers = sh
    .getRange(2, cTicker, lastRow - 1, 1)
    .getValues()
    .flat();

  let lastNonBlankIdx = -1;
  for (let i = tickers.length - 1; i >= 0; i--) {
    if (String(tickers[i] || "").trim() !== "") {
      lastNonBlankIdx = i;
      break;
    }
  }

  const lastKeepRow = lastNonBlankIdx >= 0 ? lastNonBlankIdx + 2 : 1;

  if (lastKeepRow < lastRow) {
    sh.deleteRows(lastKeepRow + 1, lastRow - lastKeepRow);
    SpreadsheetApp.flush();
    ss.toast(
      `Trimmed trailing blank rows. Last row now ${sh.getLastRow()}.`,
      "Done",
      6,
    );
  } else {
    ss.toast("No trailing blank rows to trim.", "OK", 4);
  }
}

function cleanupEtfFinnhubFields() {
  return cleanupEtfFinnhubFields_();
}

function cleanupEtfFinnhubFields_() {
  const ss = SpreadsheetApp.getActive();
  const out = ensureOutSheet_();
  const cols = getHeaderColMap_(out);

  const cTicker = cols.get("Ticker");
  if (!cTicker) throw new Error('External_Auto missing "Ticker" header');

  const lastRow = out.getLastRow();
  if (lastRow < 2) {
    ss.toast("No ETF Finnhub fields to clean.", "OK", 4);
    return;
  }

  const etfSet = getEtfTickerSet_();
  if (!etfSet.size) {
    ss.toast("No ETF tickers found.", "OK", 4);
    return;
  }

  const finnhubHeaders = [
    "Analyst Rating",
    "Score",
    "AsOf",
    "StrongBuy",
    "Buy",
    "Hold",
    "Sell",
    "StrongSell",
    "Error",
    "AvgTarget",
    "PrevAvgTarget",
    "AnalystRevisions",
    "RevisionsAsOf",
    "RevisionsError",
    "PrevScore",
    "ScoreDelta",
    "EarnMo",
    "EarnAsOf",
    "EarnError",
  ];

  const targetCols = finnhubHeaders
    .map((header) => ({ header, col: cols.get(header) }))
    .filter((x) => x.col);

  if (!targetCols.length) {
    ss.toast("No Finnhub columns found to clean.", "OK", 4);
    return;
  }

  const n = lastRow - 1;
  const tickers = out.getRange(2, cTicker, n, 1).getValues().flat();
  const rangesToClear = [];
  let cleared = 0;

  for (const target of targetCols) {
    const values = out.getRange(2, target.col, n, 1).getValues().flat();
    const formulas = out.getRange(2, target.col, n, 1).getFormulas().flat();

    for (let i = 0; i < n; i++) {
      const ticker = norm_(tickers[i]);
      if (!ticker || !etfSet.has(ticker)) continue;
      if (formulas[i]) continue;
      if (isBlank_(values[i])) continue;

      rangesToClear.push(out.getRange(i + 2, target.col).getA1Notation());
      cleared++;
    }
  }

  if (rangesToClear.length) {
    out.getRangeList(rangesToClear).clearContent();
    SpreadsheetApp.flush();
  }

  ss.toast(`Cleaned ${cleared} ETF Finnhub cells.`, "Done", 6);
}
