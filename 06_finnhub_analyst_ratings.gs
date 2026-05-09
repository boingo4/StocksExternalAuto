/******************************
 * 06_finnhub_analyst_ratings.gs
 *
 * Finnhub Analyst Ratings Refresh
 ******************************/

/**
 * Public wrapper:
 * refresh rows where:
 * - Analyst Rating is blank/Unknown
 * OR
 * - AsOf is not today
 */
function fetchFinnhubRecommendation_(symbol, apiKey) {
  const url =
    `${CFG.FINNHUB_BASE}/stock/recommendation?symbol=${encodeURIComponent(symbol)}` +
    `&token=${encodeURIComponent(apiKey)}`;

  const resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  const code = resp.getResponseCode();
  const body = resp.getContentText() || "";

  if (code !== 200) {
    throw new Error(`Finnhub HTTP ${code}: ${body.slice(0, 200)}`);
  }

  let json;

  try {
    json = JSON.parse(body || "[]");
  } catch (e) {
    throw new Error(
      `Finnhub JSON parse error: ${e.message} - body: ${body.slice(0, 100)}`,
    );
  }

  return Array.isArray(json) ? json : [];
}

function fetchFinnhubEarnings_(symbol, apiKey) {
  const url =
    `${CFG.FINNHUB_BASE}/stock/earnings?symbol=${encodeURIComponent(symbol)}` +
    `&token=${encodeURIComponent(apiKey)}`;

  const resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  const code = resp.getResponseCode();
  const body = resp.getContentText() || "";

  if (code !== 200) {
    throw new Error(`Finnhub HTTP ${code}: ${body.slice(0, 200)}`);
  }

  let json = [];

  try {
    json = JSON.parse(body || "[]");
  } catch (e) {
    throw new Error("Finnhub earnings JSON parse error");
  }

  return Array.isArray(json) ? json : [];
}

function finnhubScoreAndLabel_(counts) {
  const sb = Number(counts.strongBuy || 0);
  const b = Number(counts.buy || 0);
  const h = Number(counts.hold || 0);
  const s = Number(counts.sell || 0);
  const ss = Number(counts.strongSell || 0);

  const total = sb + b + h + s + ss;

  if (!total) {
    return { label: "Unknown", score100: "", weighted: null, total };
  }

  const weighted = (2 * sb + 1 * b - 1 * s - 2 * ss) / total;

  const label =
    weighted >= 1.2
      ? "Strong Buy"
      : weighted >= 0.4
        ? "Buy"
        : weighted > -0.4
          ? "Hold"
          : weighted > -1.2
            ? "Sell"
            : "Strong Sell";

  const score100 = Math.round(((weighted + 2) / 4) * 100);

  return { label, score100, weighted, total };
}

function refreshAnalystRatingsFinnhub_UnknownOrNotToday() {
  refreshAnalystRatingsFinnhub_Impl_({
    mode: "unknown_or_not_today",
  });
}

/**
 * Optional Active Buy wrapper.
 */
function refreshAnalystRatingsFinnhub_Impl_ActiveBuy() {
  refreshAnalystRatingsFinnhub_Impl_({
    mode: "unknown_or_not_today",
    tickers: getActiveBuyTickers_(),
  });
}

/**
 * Main implementation.
 *
 * opts:
 * - mode
 * - tickers
 */
function refreshAnalystRatingsFinnhub_Impl_(opts) {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();

  const apiKey = getFinnhubKey_();
  const apiSymbolFallbacks = makeApiSymbolResolver_();

  const out = ensureOutSheet_();
  const cols = getHeaderColMap_(out);

  const cTicker = cols.get("Ticker");
  const cRating = cols.get("Analyst Rating");
  const cScore = cols.get("Score");
  const cAsOf = cols.get("AsOf");

  const cSB = cols.get("StrongBuy");
  const cB = cols.get("Buy");
  const cH = cols.get("Hold");
  const cS = cols.get("Sell");
  const cSS = cols.get("StrongSell");

  const cErr = cols.get("Error");

  if (
    !cTicker ||
    !cRating ||
    !cScore ||
    !cAsOf
  ) {
    throw new Error(
      "External_Auto missing required Analyst columns.",
    );
  }

  const lastRow = out.getLastRow();

  if (lastRow < 2) {
    ss.toast(
      "External_Auto is empty.",
      "Info",
      4,
    );

    return;
  }

  const todayKey = Utilities.formatDate(
    new Date(),
    tz,
    "yyyy-MM-dd",
  );

  const filterSet =
    opts &&
    Array.isArray(opts.tickers) &&
    opts.tickers.length
      ? new Set(
          opts.tickers
            .map(norm_)
            .filter(Boolean),
        )
      : null;

  const n = lastRow - 1;

  const tickers = out
    .getRange(2, cTicker, n, 1)
    .getValues()
    .flat()
    .map(norm_);

  const ratings = out
    .getRange(2, cRating, n, 1)
    .getValues()
    .flat();

  const asOfs = out
    .getRange(2, cAsOf, n, 1)
    .getValues()
    .flat();

  const etfSet = getEtfTickerSet_();
  const targets = [];

  for (let i = 0; i < n; i++) {
    const t = tickers[i];

    if (!t) continue;

    if (
      filterSet &&
      !filterSet.has(t)
    ) {
      continue;
    }

    if (isEtfTicker_(t, etfSet)) {
      continue;
    }

    const r = String(
      ratings[i] || "",
    ).trim();

    const isUnknown =
      !r || r === "Unknown";

    const key = dateKey_(
      asOfs[i],
      tz,
    );

    const notToday =
      !key || key !== todayKey;

    if (isUnknown || notToday) {
      targets.push(i + 2);
    }
  }

  if (!targets.length) {
    ss.toast(
      "No Analyst rows need refresh.",
      "Done",
      4,
    );

    return;
  }

  const CURSOR_KEY =
    "FINNHUB_ANALYST_CURSOR";

  const SIG_KEY =
    "FINNHUB_ANALYST_SIG";

  const sig =
    "analyst_" +
    todayKey +
    (filterSet ? "_scoped" : "");

  let cursor =
    runState_LoadCursor_(
      CURSOR_KEY,
      SIG_KEY,
      sig,
    );

  if (
    !Number.isFinite(cursor) ||
    cursor < 0
  ) {
    cursor = 0;
  }

  const budget =
    makeTimeBudget_(240000);

  const rowsToWrite = [];

  const ratingOut = [];
  const scoreOut = [];
  const errOut = [];

  for (
    let k = cursor;
    k < targets.length;
    k++
  ) {
    if (
      !budget.hasTimeLeft(15000)
    ) {
      runState_SaveCursor_(
        CURSOR_KEY,
        SIG_KEY,
        sig,
        k,
      );

      if (rowsToWrite.length) {
        flushAnalystWrites_(
          out,
          rowsToWrite,
          ratingOut,
          scoreOut,
          errOut,
          cRating,
          cScore,
          cErr,
        );
      }

      scheduleFinnhubAnalystContinuation_();

      ss.toast(
        `Analyst refresh paused at ${k}/${targets.length}. Auto-resume scheduled.`,
        "Paused",
        6,
      );

      return;
    }

    const row = targets[k];
    const idx = row - 2;
    const t = tickers[idx];

    ss.toast(
      `Analyst Ratings ${k + 1}/${targets.length}`,
      "Running",
      2,
    );

    let latest = null;
    let lastErr = "";

    for (const sym of apiSymbolFallbacks(
      t,
    )) {
      try {
        const rec =
          fetchFinnhubRecommendation_(
            sym,
            apiKey,
          );

        if (
          Array.isArray(rec) &&
          rec.length
        ) {
          latest = rec
            .slice()
            .sort(
              (a, b) =>
                new Date(b.period) -
                new Date(a.period),
            )[0];

          lastErr = "";
          break;
        }

      } catch (e) {
        lastErr = String(
          e && e.message
            ? e.message
            : e,
        );
      }

      safeSleep_(
        CFG.FINNHUB_BASE_SLEEP_MS,
        CFG.FINNHUB_MIN_SLEEP_MS,
      );
    }

    let rating = "Unknown";
    let score = "";

    let sb = "";
    let b = "";
    let h = "";
    let s = "";
    let ssv = "";

    let err = lastErr || "";

    if (latest) {
      sb = Number(
        latest.strongBuy || 0,
      );

      b = Number(
        latest.buy || 0,
      );

      h = Number(
        latest.hold || 0,
      );

      s = Number(
        latest.sell || 0,
      );

      ssv = Number(
        latest.strongSell || 0,
      );

      const scored =
        finnhubScoreAndLabel_({
          strongBuy: sb,
          buy: b,
          hold: h,
          sell: s,
          strongSell: ssv,
        });

      rating =
        scored.label || "Unknown";

      score =
        scored.score100 ?? "";

      err = "";
    }

    out
      .getRange(row, cSB, 1, 5)
      .setValues([
        [sb, b, h, s, ssv],
      ]);

    out
      .getRange(row, cAsOf)
      .setValue(new Date());

    rowsToWrite.push(row);

    ratingOut.push([rating]);
    scoreOut.push([score]);
    errOut.push([err]);

    safeSleep_(
      CFG.FINNHUB_BASE_SLEEP_MS,
      CFG.FINNHUB_MIN_SLEEP_MS,
    );
  }

  if (rowsToWrite.length) {
    flushAnalystWrites_(
      out,
      rowsToWrite,
      ratingOut,
      scoreOut,
      errOut,
      cRating,
      cScore,
      cErr,
    );
  }

  runState_ClearCursor_(
    CURSOR_KEY,
    SIG_KEY,
  );

  ss.toast(
    `Analyst refresh complete (${targets.length} rows).`,
    "Done",
    5,
  );
}

/**
 * Batch grouped writes.
 */
function flushAnalystWrites_(
  out,
  rowsToWrite,
  ratingOut,
  scoreOut,
  errOut,
  cRating,
  cScore,
  cErr,
) {
  if (!rowsToWrite.length)
    return;

  let start = 0;

  while (
    start < rowsToWrite.length
  ) {
    let end = start;

    while (
      end + 1 <
        rowsToWrite.length &&
      rowsToWrite[end + 1] ===
        rowsToWrite[end] + 1
    ) {
      end++;
    }

    const firstRow =
      rowsToWrite[start];

    const count =
      end - start + 1;

    out
      .getRange(
        firstRow,
        cRating,
        count,
        1,
      )
      .setValues(
        ratingOut.slice(
          start,
          start + count,
        ),
      );

    out
      .getRange(
        firstRow,
        cScore,
        count,
        1,
      )
      .setValues(
        scoreOut.slice(
          start,
          start + count,
        ),
      );

    if (cErr) {
      out
        .getRange(
          firstRow,
          cErr,
          count,
          1,
        )
        .setValues(
          errOut.slice(
            start,
            start + count,
          ),
        );
    }

    start = end + 1;
  }

  SpreadsheetApp.flush();
}

/**
 * Auto-resume wrapper.
 */
function autoResumeFinnhubAnalystRefresh_() {
  refreshAnalystRatingsFinnhub_UnknownOrNotToday();
}

/**
 * Schedule continuation trigger.
 */
function scheduleFinnhubAnalystContinuation_() {
  const fn =
    "autoResumeFinnhubAnalystRefresh_";

  ScriptApp.getProjectTriggers()
    .filter(
      (t) =>
        t.getHandlerFunction() === fn,
    )
    .forEach((t) =>
      ScriptApp.deleteTrigger(t),
    );

  ScriptApp.newTrigger(fn)
    .timeBased()
    .after(125000)
    .create();
}
