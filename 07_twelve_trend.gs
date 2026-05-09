/******************************
 * 07_twelve_trend.gs
 ******************************/

function stringContainsCreditsExhausted_(msg) {
  const s = String(msg || "").toLowerCase();

  return (
    s.includes("out of api credits") ||
    s.includes("run out of api credits")
  );
}

function stringContainsMinuteLimit_(msg) {
  const s = String(msg || "").toLowerCase();

  return (
    s.includes("current minute") ||
    (s.includes("api credits were used") && s.includes("limit being")) ||
    (s.includes("wait for the next minute") && s.includes("api credits"))
  );
}

function stringContainsRetryableTwelveHttp_(msg) {
  const s = String(msg || "").toLowerCase();

  return (
    s.includes("twelve http 502") ||
    s.includes("twelve http 504") ||
    s.includes("http 502") ||
    s.includes("http 504")
  );
}

function scheduleOneTimeContinuation_(functionName, delayMs) {
  const props = PropertiesService.getScriptProperties();
  const key = "CONT_TRIGGER_" + functionName;

  const oldId = props.getProperty(key);

  if (oldId) {
    const triggers = ScriptApp.getProjectTriggers();

    for (const t of triggers) {
      try {
        if (t.getUniqueId && t.getUniqueId() === oldId) {
          ScriptApp.deleteTrigger(t);
          break;
        }
      } catch (_) {}
    }

    props.deleteProperty(key);
  }

  const trigger = ScriptApp.newTrigger(functionName)
    .timeBased()
    .after(delayMs || 125000)
    .create();

  try {
    if (trigger.getUniqueId) {
      props.setProperty(key, trigger.getUniqueId());
    }
  } catch (_) {}
}

function clearContinuationTrigger_(functionName) {
  const props = PropertiesService.getScriptProperties();
  const key = "CONT_TRIGGER_" + functionName;
  const oldId = props.getProperty(key);

  if (!oldId) {
    return;
  }

  const triggers = ScriptApp.getProjectTriggers();

  for (const t of triggers) {
    try {
      if (t.getUniqueId && t.getUniqueId() === oldId) {
        ScriptApp.deleteTrigger(t);
        break;
      }
    } catch (_) {}
  }

  props.deleteProperty(key);
}

function autoResumeTrendRefresh_() {
  refreshTrend_TwelveData_ErrOrNotToday();
}

function fetchTimeSeriesBatch_(symbols, outputsize, apiKey) {
  const key = apiKey || getTwelveKey_();

  const base = `${CFG.TWELVE_BASE}/time_series`;

  const qs =
    "symbol=" +
    encodeURIComponent(symbols.join(",")) +
    "&interval=1day" +
    "&outputsize=" +
    encodeURIComponent(String(outputsize || 200)) +
    "&apikey=" +
    encodeURIComponent(key);

  const url = base + "?" + qs;

  let lastErr = "";
  const maxAttempts = 3;

  for (let attempt = 1; attempt <= maxAttempts; attempt++) {
    try {
      const resp = UrlFetchApp.fetch(url, {
        muteHttpExceptions: true,
      });

      const code = resp.getResponseCode();
      const text = resp.getContentText() || "";

      if (code !== 200) {
        const errMsg = `Twelve HTTP ${code}: ${text.slice(0, 200)}`;

        if ((code === 502 || code === 504) && attempt < maxAttempts) {
          safeSleep_(3000 * attempt, 3000 * attempt);
          lastErr = errMsg;
          continue;
        }

        throw new Error(errMsg);
      }

      let json;

      try {
        json = JSON.parse(text);
      } catch (e) {
        throw new Error(
          "Twelve JSON parse error: " +
            String(e && e.message ? e.message : e),
        );
      }

      if (
        json &&
        json.status &&
        String(json.status).toLowerCase() === "error"
      ) {
        const msg = json.message || "Twelve error";

        if (
          attempt < maxAttempts &&
          !stringContainsCreditsExhausted_(msg) &&
          !stringContainsMinuteLimit_(msg) &&
          (String(msg).includes("502") || String(msg).includes("504"))
        ) {
          safeSleep_(3000 * attempt, 3000 * attempt);
          lastErr = msg;
          continue;
        }

        throw new Error(msg);
      }

      return json;
    } catch (e) {
      const msg = String(e && e.message ? e.message : e);
      lastErr = msg;

      if (
        attempt < maxAttempts &&
        stringContainsRetryableTwelveHttp_(msg) &&
        !stringContainsCreditsExhausted_(msg) &&
        !stringContainsMinuteLimit_(msg)
      ) {
        safeSleep_(3000 * attempt, 3000 * attempt);
        continue;
      }

      throw new Error(lastErr);
    }
  }

  throw new Error(lastErr || "Twelve batch fetch failed");
}

function classifyTrend_(smaFast, smaSlow) {
  if (!Number.isFinite(smaFast) || !Number.isFinite(smaSlow)) {
    return "Unknown";
  }

  if (smaFast > smaSlow) {
    return "Uptrend";
  }

  if (smaFast < smaSlow) {
    return "Downtrend";
  }

  return "Sideways";
}

function parseSeriesToSMAs_(seriesJson, want50, want200) {
  const values = seriesJson && seriesJson.values
    ? seriesJson.values
    : null;

  if (!values || !values.length) {
    return { err: "No values returned" };
  }

  const closes = [];

  for (let i = 0; i < values.length; i++) {
    const c = Number(values[i].close);

    if (Number.isFinite(c)) {
      closes.push(c);
    }
  }

  if (closes.length < want200) {
    return {
      err: `Insufficient closes (${closes.length}) for SMA${want200}`,
    };
  }

  function avgFirstN(n) {
    let s = 0;

    for (let i = 0; i < n; i++) {
      s += closes[i];
    }

    return s / n;
  }

  return {
    sma50: avgFirstN(want50),
    sma200: avgFirstN(want200),
    err: "",
  };
}

function refreshTrend_TwelveData_Full() {
  refreshTrend_TwelveData_Impl_({ mode: "full" });
}

function refreshTrend_TwelveData_ErrOrNotToday() {
  refreshTrend_TwelveData_Impl_({ mode: "err_or_not_today" });
}

function refreshTrend_TwelveData_ActiveBuy_Full() {
  const tickers = getActiveBuyTickers_();

  refreshTrend_TwelveData_Impl_({
    mode: "full",
    tickers,
  });
}

function refreshTrend_TwelveData_ActiveBuy_ErrOrNotToday_Impl_() {
  const tickers = getActiveBuyTickers_();

  refreshTrend_TwelveData_Impl_({
    mode: "err_or_not_today",
    tickers,
  });
}

function buildNormalizedBatchMap_(batchResp) {
  const map = {};

  if (!batchResp || typeof batchResp !== "object") {
    return map;
  }

  if (Array.isArray(batchResp.values)) {
    map.__SINGLE__ = batchResp;
    return map;
  }

  if (batchResp.data && Array.isArray(batchResp.data.values)) {
    map.__SINGLE__ = batchResp.data;
    return map;
  }

  for (const k of Object.keys(batchResp)) {
    map[String(k).toUpperCase()] = batchResp[k];
  }

  return map;
}

function getPayloadForSymbol_(normMap, sym) {
  if (!normMap) {
    return null;
  }

  if (normMap.__SINGLE__) {
    return normMap.__SINGLE__;
  }

  const up = String(sym || "").toUpperCase();

  return normMap[up] || null;
}

function refreshTrend_TwelveData_Impl_(opts) {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  const todayKey = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
  const apiKey = getTwelveKey_();

  const apiSymbolFallbacks = makeApiSymbolResolver_();

  const out = ensureOutSheet_();
  const cols = getHeaderColMap_(out);

  const cTicker = cols.get("Ticker");
  const cTrend = cols.get("Trend");
  const cSMA50 = cols.get("SMA50");
  const cSMA200 = cols.get("SMA200");
  const cAsOf = cols.get("TrendAsOf");
  const cErr = cols.get("TrendError");

  if (!cTicker || !cTrend || !cSMA50 || !cSMA200 || !cAsOf || !cErr) {
    throw new Error(
      "External_Auto missing Trend columns.",
    );
  }

  const lastRow = out.getLastRow();

  if (lastRow < 2) {
    SpreadsheetApp.getUi().alert(
      "External_Auto is empty. Run rebuild first.",
    );

    return;
  }

  const budget = makeTimeBudget_(240000);

  const CURSOR_KEY = "TWELVE_TREND_CURSOR";
  const SIG_KEY = "TWELVE_TREND_CURSOR_SIG";

  const mode = opts && opts.mode
    ? opts.mode
    : "full";

  const filterSet =
    opts && Array.isArray(opts.tickers) && opts.tickers.length
      ? new Set(opts.tickers.map(norm_).filter(Boolean))
      : null;

  const continuationFn = filterSet
    ? "refreshTrend_TwelveData_ActiveBuy_ErrOrNotToday"
    : "autoResumeTrendRefresh_";

  const sig =
    "twelve_trend_" +
    mode +
    "_" +
    todayKey +
    (filterSet ? "_scoped" : "") +
    "_v2";

  let cursor = runState_LoadCursor_(CURSOR_KEY, SIG_KEY, sig);

  const numRows = lastRow - 1;

  const tickers = out
    .getRange(2, cTicker, numRows, 1)
    .getValues()
    .flat()
    .map(norm_);

  const asofs = out
    .getRange(2, cAsOf, numRows, 1)
    .getValues()
    .flat();

  const errs = out
    .getRange(2, cErr, numRows, 1)
    .getValues()
    .flat()
    .map((v) => String(v || "").trim());

  const targets = [];

  for (let i = 0; i < tickers.length; i++) {
    const t = tickers[i];

    if (!t) {
      continue;
    }

    if (filterSet && !filterSet.has(t)) {
      continue;
    }

    if (mode === "full") {
      targets.push(i + 2);
      continue;
    }

    const key = dateKey_(asofs[i], tz);
    const notToday = !key || key !== todayKey;
    const hasErr = !!errs[i];

    if (hasErr || notToday) {
      targets.push(i + 2);
    }
  }

  if (!targets.length) {
    clearContinuationTrigger_(continuationFn);
    runState_ClearCursor_(CURSOR_KEY, SIG_KEY);

    SpreadsheetApp.getUi().alert(
      "No Twelve Data trend rows need refresh.",
    );

    return;
  }

  const jobs = targets.map((row) => {
    const t = norm_(out.getRange(row, cTicker).getValue());
    const primary = apiSymbolFallbacks(t)[0];

    return {
      row,
      ticker: t,
      symbol: primary,
    };
  });

  const BATCH_SIZE = 5;
  const MAX_BATCHES_PER_RUN = 1;
  const WANT50 = 50;
  const WANT200 = 200;

  const now = new Date();

  const jobChunks = chunk_(jobs, BATCH_SIZE);
  let batchesThisRun = 0;

  if (!Number.isFinite(cursor) || cursor < 0) {
    cursor = 0;
  }

  if (cursor >= jobChunks.length) {
    cursor = 0;
  }

  let done = cursor * BATCH_SIZE;

  function pauseAndResume_(bi, message) {
    runState_SaveCursor_(CURSOR_KEY, SIG_KEY, sig, bi);

    scheduleOneTimeContinuation_(continuationFn, 125000);

    ss.toast(message, "Paused", 8);

    SpreadsheetApp.flush();
  }

  for (let bi = cursor; bi < jobChunks.length; bi++) {
    if (!budget.hasTimeLeft(15000)) {
      pauseAndResume_(
        bi,
        `Paused before batch ${bi + 1}/${jobChunks.length}; auto-resume scheduled.`,
      );

      return;
    }

    const batch = jobChunks[bi];

    ss.toast(
      `Twelve Trend (batch ${bi + 1}/${jobChunks.length}): ${done}/${jobs.length}`,
      "Refreshing",
      5,
    );

    const symbols = batch.map((j) => j.symbol);

    let batchResp;

    try {
      batchResp = fetchTimeSeriesBatch_(symbols, WANT200, apiKey);
    } catch (e) {
      const msg = String(e && e.message ? e.message : e);

      const batchValues = batch.map(() => [
        "Unknown",
        "",
        "",
        now,
        msg || "Batch fetch failed",
      ]);

      const rows = batch.map((j) => j.row);

      for (let i = 0; i < rows.length; i++) {
        out
          .getRange(rows[i], cTrend, 1, 5)
          .setValues([batchValues[i]]);
      }

      done += batch.length;

      if (
        stringContainsCreditsExhausted_(msg) ||
        stringContainsMinuteLimit_(msg)
      ) {
        pauseAndResume_(
          bi,
          "TwelveData minute/credit limit hit — auto-resume scheduled.",
        );

        return;
      }

      pauseAndResume_(
        bi + 1,
        `Twelve Trend paused after batch ${bi + 1}/${jobChunks.length}; auto-resume scheduled.`,
      );

      return;
    }

    const normMap = buildNormalizedBatchMap_(batchResp);

    const pendingWrites = [];

    for (const j of batch) {
      const payload = getPayloadForSymbol_(normMap, j.symbol);

      let errMsg = "";
      let sma50 = NaN;
      let sma200 = NaN;

      if (!payload) {
        errMsg = "Missing symbol payload in batch response";
      } else if (
        payload.status &&
        String(payload.status).toLowerCase() === "error"
      ) {
        errMsg = payload.message || "Symbol error";
      } else {
        const parsed = parseSeriesToSMAs_(payload, WANT50, WANT200);

        if (parsed.err) {
          errMsg = parsed.err;
        } else {
          sma50 = parsed.sma50;
          sma200 = parsed.sma200;
        }
      }

      if (!Number.isFinite(sma50) || !Number.isFinite(sma200)) {
        let lastErr = errMsg || "Unknown";

        const fallbacks = apiSymbolFallbacks(j.ticker).slice(1);

        for (const sym2 of fallbacks) {
          try {
            const singleResp = fetchTimeSeriesBatch_(
              [sym2],
              WANT200,
              apiKey,
            );

            const singleMap = buildNormalizedBatchMap_(singleResp);

            const singlePayload =
              getPayloadForSymbol_(singleMap, sym2) || singleResp;

            if (
              singlePayload &&
              !(
                singlePayload.status &&
                String(singlePayload.status).toLowerCase() === "error"
              )
            ) {
              const parsed2 = parseSeriesToSMAs_(
                singlePayload,
                WANT50,
                WANT200,
              );

              if (!parsed2.err) {
                sma50 = parsed2.sma50;
                sma200 = parsed2.sma200;
                lastErr = "";
                break;
              } else {
                lastErr = parsed2.err;
              }
            } else {
              lastErr =
                singlePayload && singlePayload.message
                  ? singlePayload.message
                  : "Fallback symbol error";
            }
          } catch (e2) {
            lastErr = String(e2 && e2.message ? e2.message : e2);

            if (
              stringContainsCreditsExhausted_(lastErr) ||
              stringContainsMinuteLimit_(lastErr)
            ) {
              pendingWrites.push({
                row: j.row,
                values: [
                  "Unknown",
                  "",
                  "",
                  now,
                  lastErr,
                ],
              });

              for (const w of pendingWrites) {
                out
                  .getRange(w.row, cTrend, 1, 5)
                  .setValues([w.values]);
              }

              pauseAndResume_(
                bi,
                "TwelveData minute/credit limit hit — auto-resume scheduled.",
              );

              return;
            }
          }

          safeSleep_(1500, 1500);
        }

        if (!Number.isFinite(sma50) || !Number.isFinite(sma200)) {
          pendingWrites.push({
            row: j.row,
            values: [
              "Unknown",
              "",
              "",
              now,
              lastErr || "Unknown",
            ],
          });
        } else {
          const trend = classifyTrend_(sma50, sma200);

          pendingWrites.push({
            row: j.row,
            values: [
              trend,
              sma50,
              sma200,
              now,
              "",
            ],
          });
        }
      } else {
        const trend = classifyTrend_(sma50, sma200);

        pendingWrites.push({
          row: j.row,
          values: [
            trend,
            sma50,
            sma200,
            now,
            "",
          ],
        });
      }

      done++;
    }

    for (const w of pendingWrites) {
      out
        .getRange(w.row, cTrend, 1, 5)
        .setValues([w.values]);
    }

    SpreadsheetApp.flush();

    batchesThisRun++;

    if (bi + 1 < jobChunks.length && batchesThisRun >= MAX_BATCHES_PER_RUN) {
      pauseAndResume_(
        bi + 1,
        `Twelve Trend paused after batch ${bi + 1}/${jobChunks.length}; auto-resume scheduled.`,
      );

      return;
    }
  }

  runState_ClearCursor_(CURSOR_KEY, SIG_KEY);
  clearContinuationTrigger_(continuationFn);

  ss.toast(
    `Twelve trend refresh complete (${targets.length} rows).`,
    "Done",
    6,
  );
}
