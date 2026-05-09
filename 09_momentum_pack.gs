/******************************
 * 09_momentum_pack.gs
 *
 * Momentum Pack:
 * - RS/Vol (Twelve Data time_series; SPY benchmark)
 * - Earnings Momentum (Finnhub earnings: Beat/Miss/Meet)
 *
 * Goals:
 * - Never wipe prior work
 * - Resume safely across 6-min execution limits
 * - Active-buy scoping available to avoid API limits
 ******************************/

function refreshMomentumPack() {
  return refreshMomentumPack_Impl_({ scope: "sheet" });
}

function refreshMomentumPack_ActiveBuy() {
  return refreshMomentumPack_Impl_({ scope: "active" });
}

/**
 * Auto-resume wrapper.
 * Resumes using persisted scope.
 */
function autoResumeMomentumPack_() {
  const props = PropertiesService.getScriptProperties();
  const scope = props.getProperty("MOMENTUM_SCOPE") || "active";
  refreshMomentumPack_Impl_({ scope });
}

/**
 * Momentum continuation scheduling.
 */
function scheduleMomentumContinuation_(delayMs) {
  const fnName = "autoResumeMomentumPack_";
  const key = "CONT_TRIGGER_" + fnName;
  const props = PropertiesService.getScriptProperties();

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

  const trigger = ScriptApp.newTrigger(fnName)
    .timeBased()
    .after(delayMs || 125000)
    .create();

  try {
    if (trigger.getUniqueId) {
      props.setProperty(key, trigger.getUniqueId());
    }
  } catch (_) {}
}

function clearMomentumContinuation_() {
  const fnName = "autoResumeMomentumPack_";
  const key = "CONT_TRIGGER_" + fnName;
  const props = PropertiesService.getScriptProperties();

  const oldId = props.getProperty(key);
  if (!oldId) return;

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

function refreshMomentumPack_Impl_(opts) {
  const ss = SpreadsheetApp.getActive();
  const budget = makeTimeBudget_(240000);

  const scope = (opts && opts.scope) || "sheet";

  PropertiesService.getScriptProperties().setProperty(
    "MOMENTUM_SCOPE",
    scope,
  );

  console.log(`[MomentumPack] start scope=${scope}`);

  const rsVolResult = refreshRelStrAndVol_TwelveData_Impl_({ scope });

  if (!rsVolResult.ok) {
    if (rsVolResult.blockedByMinute) {
      scheduleMomentumContinuation_(125000);
      ss.toast(
        "Momentum RS/Vol paused (TwelveData minute limit). Auto-resume scheduled.",
        "Paused",
        8,
      );
      console.log("[MomentumPack] RS/Vol blockedByMinute=true");
      return;
    }

    if (rsVolResult.blockedByCredits) {
      ss.toast(
        "Momentum RS/Vol skipped (TwelveData out of daily credits). Running Earnings only…",
        "Info",
        8,
      );
      console.log("[MomentumPack] RS/Vol blockedByCredits=true");
    } else {
      scheduleMomentumContinuation_(125000);
      ss.toast(
        "Momentum Pack paused (RS/Vol). Auto-resume scheduled.",
        "Paused",
        6,
      );
      console.log("[MomentumPack] RS/Vol paused (generic)");
      return;
    }
  }

  if (!budget.hasTimeLeft(15000)) {
    scheduleMomentumContinuation_(125000);
    ss.toast(
      "Momentum Pack paused before Earnings (avoid timeout). Auto-resume scheduled.",
      "Paused",
      6,
    );
    console.log("[MomentumPack] paused before earnings (time)");
    return;
  }

  const didFinishEarn = refreshEarningsMomentum_Finnhub_Impl_({ scope });

  if (!didFinishEarn) {
    scheduleMomentumContinuation_(125000);
    ss.toast(
      "Momentum Pack paused (Earnings). Auto-resume scheduled.",
      "Paused",
      6,
    );
    console.log("[MomentumPack] paused during earnings");
    return;
  }

  clearMomentumContinuation_();
  ss.toast("Momentum Pack complete.", "Done", 6);
  console.log("[MomentumPack] complete");
}

/**
 * -----------------------------
 * Helpers: scoping tickers → External_Auto row indexes
 * -----------------------------
 */
function buildRowIndexByTicker_(out, cTicker) {
  const lastRow = out.getLastRow();
  const map = new Map();
  if (lastRow < 2) return map;

  const vals = out.getRange(2, cTicker, lastRow - 1, 1).getValues().flat();

  for (let i = 0; i < vals.length; i++) {
    const t = norm_(vals[i]);
    if (!t) continue;
    if (!map.has(t)) map.set(t, i);
  }

  return map;
}

function buildAllowedRefreshRowIdx_(out, cols, opts) {
  const cRefreshStatus = cols.get("RefreshStatus");
  if (!cRefreshStatus) {
    throw new Error("External_Auto missing RefreshStatus column.");
  }

  const lastRow = out.getLastRow();
  const set = new Set();
  if (lastRow < 2) return set;

  const vals = out
    .getRange(2, cRefreshStatus, lastRow - 1, 1)
    .getValues()
    .flat();

  for (let i = 0; i < vals.length; i++) {
    const status = String(vals[i] || "").trim().toUpperCase();
    if (status === "REFRESH") set.add(i);
  }

  return set;
}

function hasRefreshStatusCol_(cols) {
  return !!cols.get("RefreshStatus");
}

function isBlank_(v) {
  return v === "" || v === null || v === undefined;
}

function toNumberOrNull_(v) {
  const n = Number(v);
  return Number.isFinite(n) ? n : null;
}

function stringContainsDailyCreditsExhausted_(msg) {
  const s = String(msg || "").toLowerCase();
  return (
    s.includes("out of api credits") ||
    s.includes("run out of api credits") ||
    (s.includes("current limit") &&
      s.includes("api credits") &&
      !s.includes("current minute"))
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

function twelvePayloadToCloses_(payload) {
  if (!payload || !Array.isArray(payload.values)) return [];

  const closes = [];
  for (const r of payload.values) {
    const c = Number(r && r.close);
    if (Number.isFinite(c)) closes.push(c);
  }

  return closes;
}

/**
 * -----------------------------
 * RS / VOL (Twelve Data)
 * -----------------------------
 */
function refreshRelStrAndVol_TwelveData_Impl_(opts) {
  const ss = SpreadsheetApp.getActive();
  const apiKey = getTwelveKey_();
  const apiSymbolFallbacks = makeApiSymbolResolver_();

  const out = ensureOutSheet_();
  const cols = getHeaderColMap_(out);

  const cTicker = cols.get("Ticker");
  const cRel3 = cols.get("RelStr3M");
  const cRel6 = cols.get("RelStr6M");
  const cVol3 = cols.get("Vol3M");
  const cVolRg = cols.get("VolRegime");

  if (!cTicker || !cRel3 || !cRel6 || !cVol3 || !cVolRg) {
    throw new Error(
      "External_Auto missing one or more Momentum columns (Rel/Vol).",
    );
  }

  const lastRow = out.getLastRow();
  if (lastRow < 2) {
    return { ok: true, blockedByCredits: false, blockedByMinute: false };
  }

  const n = lastRow - 1;

  const rel3Out = out.getRange(2, cRel3, n, 1).getValues();
  const rel6Out = out.getRange(2, cRel6, n, 1).getValues();
  const vol3Out = out.getRange(2, cVol3, n, 1).getValues();
  const volRgOut = out.getRange(2, cVolRg, n, 1).getValues();

  function writeRsVolOutputs_() {
    out.getRange(2, cRel3, n, 1).setValues(rel3Out);
    out.getRange(2, cRel6, n, 1).setValues(rel6Out);
    out.getRange(2, cVol3, n, 1).setValues(vol3Out);
    out.getRange(2, cVolRg, n, 1).setValues(volRgOut);
    SpreadsheetApp.flush();
  }

  let allowedRowIdx = null;
  const scope = (opts && opts.scope) || "sheet";

  if (hasRefreshStatusCol_(cols)) {
    allowedRowIdx = buildAllowedRefreshRowIdx_(out, cols, opts);
    console.log(
      `[RSVol] using RefreshStatus; REFRESH rows=${allowedRowIdx.size}`,
    );
  } else if (scope === "active") {
    const active = getActiveBuyTickers_();
    console.log(`[RSVol] legacy active tickers=${active.length}`);

    const idxByTicker = buildRowIndexByTicker_(out, cTicker);
    allowedRowIdx = new Set();

    for (const t of active) {
      const idx = idxByTicker.get(norm_(t));
      if (idx !== undefined) allowedRowIdx.add(idx);
    }

    console.log(
      `[RSVol] allowed rows matched in External_Auto=${allowedRowIdx.size}`,
    );
  }

  const tickersCol = out.getRange(2, cTicker, n, 1).getValues().flat();
  const jobs = [];

  for (let i = 0; i < n; i++) {
    if (allowedRowIdx && !allowedRowIdx.has(i)) continue;

    const t = norm_(tickersCol[i]);
    if (!t) continue;

    const vr = String(volRgOut[i][0] || "").trim();

    if (vr === "Insufficient history" || vr === "No data") continue;

    const rel3Blank = isBlank_(rel3Out[i][0]);
    const rel6Blank = isBlank_(rel6Out[i][0]);
    const vol3Blank = isBlank_(vol3Out[i][0]);

    const vrNeeds = !vr || vr === "Unknown";
    const vol3Num = toNumberOrNull_(vol3Out[i][0]);

    const needsWork =
      rel3Blank ||
      rel6Blank ||
      vol3Blank ||
      (vrNeeds && (vol3Num != null || !vol3Blank));

    if (needsWork) jobs.push({ rowIdx: i, ticker: t });
  }

  console.log(`[RSVol] scope=${scope} totalRows=${n} jobs=${jobs.length}`);

  if (!jobs.length) {
    return { ok: true, blockedByCredits: false, blockedByMinute: false };
  }

  const CURSOR =
    scope === "active"
      ? "MOMENTUM_RSVOL_CURSOR_ACTIVE"
      : "MOMENTUM_RSVOL_CURSOR";
  const SIG =
    scope === "active" ? "MOMENTUM_RSVOL_SIG_ACTIVE" : "MOMENTUM_RSVOL_SIG";

  const sig = hasRefreshStatusCol_(cols)
    ? `rsvoll|refreshstatus|v7`
    : `rsvoll|${scope}|v6`;

  let cursor = runState_LoadCursor_(CURSOR, SIG, sig);
  if (!Number.isFinite(cursor) || cursor < 0) cursor = 0;
  if (cursor >= jobs.length) cursor = 0;

  console.log(`[RSVol] cursor=${cursor}`);

  const budget = makeTimeBudget_(240000);

  const want63 = 63;
  const want126 = 126;
  const outputsize = 220;
  const BENCH = "SPY";

  const BATCH = 3;

  function computeReturn_(closes, nDays) {
    if (!closes || closes.length <= nDays) return null;

    const now = closes[0];
    const then = closes[nDays];

    if (!Number.isFinite(now) || !Number.isFinite(then) || then === 0) {
      return null;
    }

    return now / then - 1;
  }

  function computeVol_(closes, nDays) {
    if (!closes || closes.length <= nDays + 1) return null;

    const rs = [];

    for (let i = 0; i < nDays; i++) {
      const a = closes[i];
      const b = closes[i + 1];

      if (!Number.isFinite(a) || !Number.isFinite(b) || b === 0) continue;

      rs.push(Math.log(a / b));
    }

    if (rs.length < Math.floor(nDays * 0.8)) return null;

    let mean = 0;
    for (const x of rs) mean += x;
    mean /= rs.length;

    let v = 0;
    for (const x of rs) v += (x - mean) * (x - mean);
    v /= rs.length;

    return Math.sqrt(v) * Math.sqrt(252);
  }

  function fetchClosesSingle_(sym) {
    const url =
      `${CFG.TWELVE_BASE}/time_series?symbol=${encodeURIComponent(sym)}` +
      `&interval=1day&outputsize=${encodeURIComponent(String(outputsize))}` +
      `&apikey=${encodeURIComponent(apiKey)}`;

    const resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    const code = resp.getResponseCode();
    const text = resp.getContentText() || "";

    if (code !== 200) {
      throw new Error(`Twelve HTTP ${code}: ${text.slice(0, 160)}`);
    }

    let json = {};
    try {
      json = JSON.parse(text);
    } catch (_) {
      json = {};
    }

    if (json && json.status && String(json.status).toLowerCase() === "error") {
      throw new Error(json.message || "Twelve error");
    }

    if (!Array.isArray(json.values) || !json.values.length) {
      throw new Error("Twelve: no values");
    }

    const closes = twelvePayloadToCloses_(json);
    if (!closes.length) throw new Error("Twelve: no numeric closes");

    return closes;
  }

  function fetchClosesBatchMaybe_(symbols, wantBars) {
    const outMap = {};

    if (typeof fetchTimeSeriesBatch_ === "function") {
      const raw = fetchTimeSeriesBatch_(symbols, wantBars, apiKey);

      if (raw && raw.status && String(raw.status).toLowerCase() === "error") {
        throw new Error(raw.message || "Twelve batch error");
      }

      const keyToPayload = {};
      if (raw && typeof raw === "object") {
        for (const k of Object.keys(raw)) {
          keyToPayload[String(k).toUpperCase()] = raw[k];
        }
      }

      for (const s of symbols) {
        const payload = keyToPayload[String(s).toUpperCase()] || null;
        const closes = twelvePayloadToCloses_(payload);

        if (closes.length) {
          outMap[s] = closes;
        }
      }

      return outMap;
    }

    for (const s of symbols) {
      try {
        outMap[s] = fetchClosesSingle_(s);
      } catch (_) {}

      safeSleep_(150, 150);
    }

    return outMap;
  }

  let benchCloses;

  try {
    benchCloses = fetchClosesSingle_(BENCH);
  } catch (e) {
    const msg = String(e && e.message ? e.message : e);

    return {
      ok: false,
      blockedByCredits: stringContainsDailyCreditsExhausted_(msg),
      blockedByMinute: stringContainsMinuteLimit_(msg),
    };
  }

  const benchRet3 = computeReturn_(benchCloses, want63);
  const benchRet6 = computeReturn_(benchCloses, want126);
  const benchVol3 = computeVol_(benchCloses, want63);

  if (
    benchRet3 == null ||
    benchRet6 == null ||
    benchVol3 == null ||
    benchVol3 <= 0
  ) {
    console.log("[RSVol] benchmark issue");

    return {
      ok: false,
      blockedByCredits: false,
      blockedByMinute: false,
    };
  }

  for (let j = cursor; j < jobs.length; j += BATCH) {
    if (!budget.hasTimeLeft(15000)) {
      runState_SaveCursor_(CURSOR, SIG, sig, j);
      writeRsVolOutputs_();

      return {
        ok: false,
        blockedByCredits: false,
        blockedByMinute: false,
      };
    }

    const batchJobs = jobs.slice(j, j + BATCH);

    ss.toast(
      `Momentum RS/Vol (${scope}): ${Math.min(j + BATCH, jobs.length)}/${jobs.length}`,
      "Running",
      4,
    );

    let primaryMap = {};

    try {
      const primarySyms = batchJobs.map((x) => x.ticker);
      primaryMap = fetchClosesBatchMaybe_(primarySyms, outputsize);

    } catch (e) {
      const msg = String(e && e.message ? e.message : e);

      console.log(`[RSVol] batch fetch error: ${msg}`);

      if (stringContainsMinuteLimit_(msg)) {
        runState_SaveCursor_(CURSOR, SIG, sig, j);
        writeRsVolOutputs_();

        return {
          ok: false,
          blockedByCredits: false,
          blockedByMinute: true,
        };
      }

      if (stringContainsDailyCreditsExhausted_(msg)) {
        runState_SaveCursor_(CURSOR, SIG, sig, j);
        writeRsVolOutputs_();

        return {
          ok: false,
          blockedByCredits: true,
          blockedByMinute: false,
        };
      }

      primaryMap = {};
    }

    for (const job of batchJobs) {
      const row = job.rowIdx;

      const rel3Blank = isBlank_(rel3Out[row][0]);
      const rel6Blank = isBlank_(rel6Out[row][0]);
      const vol3Blank = isBlank_(vol3Out[row][0]);

      const vrNow = String(volRgOut[row][0] || "").trim();
      const vrNeeds = !vrNow || vrNow === "Unknown";

      let closes = primaryMap[job.ticker] || null;

      const needsAny =
        rel3Blank ||
        rel6Blank ||
        vol3Blank ||
        vrNeeds;

      if (!closes && needsAny) {
        const fallbacks = apiSymbolFallbacks(job.ticker);

        for (const sym of fallbacks) {
          try {
            closes = fetchClosesSingle_(sym);
            break;

          } catch (e) {
            const msg = String(e && e.message ? e.message : e);

            if (stringContainsMinuteLimit_(msg)) {
              runState_SaveCursor_(CURSOR, SIG, sig, j);
              writeRsVolOutputs_();

              return {
                ok: false,
                blockedByCredits: false,
                blockedByMinute: true,
              };
            }

            if (stringContainsDailyCreditsExhausted_(msg)) {
              runState_SaveCursor_(CURSOR, SIG, sig, j);
              writeRsVolOutputs_();

              return {
                ok: false,
                blockedByCredits: true,
                blockedByMinute: false,
              };
            }
          }

          safeSleep_(200, 200);
        }
      }

      if (!closes || !closes.length) {
        if (rel3Blank) rel3Out[row][0] = "";
        if (rel6Blank) rel6Out[row][0] = "";
        if (vol3Blank) vol3Out[row][0] = "";

        if (!volRgOut[row][0] || volRgOut[row][0] === "Unknown") {
          volRgOut[row][0] = "No data";
        }

        continue;
      }

      if (closes.length <= want126) {
        rel3Out[row][0] = "";
        rel6Out[row][0] = "";
        vol3Out[row][0] = "";
        volRgOut[row][0] = "Insufficient history";

        continue;
      }

      const ret3 = computeReturn_(closes, want63);
      const ret6 = computeReturn_(closes, want126);
      const vol3 = computeVol_(closes, want63);

      if (rel3Blank && ret3 != null) {
        rel3Out[row][0] = ret3 - benchRet3;
      }

      if (rel6Blank && ret6 != null) {
        rel6Out[row][0] = ret6 - benchRet6;
      }

      if (vol3Blank && vol3 != null) {
        vol3Out[row][0] = vol3;
      }

      const volForRegime =
        vol3 != null ? vol3 : toNumberOrNull_(vol3Out[row][0]);

      if (vrNeeds && volForRegime != null && benchVol3 > 0) {
        volRgOut[row][0] =
          volForRegime / benchVol3 >= 1.5
            ? "High"
            : "Normal";

      } else if (vrNeeds && vrNow === "") {
        volRgOut[row][0] = "Unknown";
      }

      safeSleep_(120, 120);
    }

    writeRsVolOutputs_();

    // Stop cleanly after one RS/Vol batch.
    // This avoids long blocking sleeps and lets continuation handle TwelveData pacing.
    if (j + BATCH < jobs.length) {
      runState_SaveCursor_(CURSOR, SIG, sig, j + BATCH);
      scheduleMomentumContinuation_(125000);

      return {
        ok: false,
        blockedByCredits: false,
        blockedByMinute: true,
      };
    }
  }

  runState_ClearCursor_(CURSOR, SIG);
  writeRsVolOutputs_();

  return {
    ok: true,
    blockedByCredits: false,
    blockedByMinute: false,
  };
}

/**
 * -----------------------------
 * Earnings Momentum (Finnhub)
 * -----------------------------
 */
function refreshEarningsMomentum_Finnhub_Impl_(opts) {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  const todayKey = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");

  const apiKey = getFinnhubKey_();
  const apiSymbolFallbacks = makeApiSymbolResolver_();

  const out = ensureOutSheet_();
  const cols = getHeaderColMap_(out);

  const cTicker = cols.get("Ticker");
  const cMo = cols.get("EarnMo");
  const cAsOf = cols.get("EarnAsOf");
  const cErr = cols.get("EarnError");

  if (!cTicker || !cMo || !cAsOf || !cErr) {
    throw new Error(
      "External_Auto missing one or more Earnings columns (EarnMo/EarnAsOf/EarnError).",
    );
  }

  const lastRow = out.getLastRow();
  if (lastRow < 2) return true;

  const n = lastRow - 1;
  const scope = (opts && opts.scope) || "sheet";

  let allowedRowIdx = null;

  if (hasRefreshStatusCol_(cols)) {
    allowedRowIdx = buildAllowedRefreshRowIdx_(out, cols, opts);
    console.log(
      `[Earnings] using RefreshStatus; REFRESH rows=${allowedRowIdx.size}`,
    );
  } else if (scope === "active") {
    const active = getActiveBuyTickers_();
    console.log(`[Earnings] legacy active tickers=${active.length}`);

    const idxByTicker = buildRowIndexByTicker_(out, cTicker);
    allowedRowIdx = new Set();

    for (const t of active) {
      const idx = idxByTicker.get(norm_(t));
      if (idx !== undefined) allowedRowIdx.add(idx);
    }

    console.log(`[Earnings] allowed rows matched=${allowedRowIdx.size}`);
  }

  const budget = makeTimeBudget_(240000);

  const CURSOR =
    scope === "active"
      ? "MOMENTUM_EARN_CURSOR_ACTIVE"
      : "MOMENTUM_EARN_CURSOR";

  const SIG =
    scope === "active"
      ? "MOMENTUM_EARN_SIG_ACTIVE"
      : "MOMENTUM_EARN_SIG";

  const sig = hasRefreshStatusCol_(cols)
    ? `earn|refreshstatus|${todayKey}|v5`
    : `earn|${scope}|${todayKey}|v4`;

  let cursor = runState_LoadCursor_(CURSOR, SIG, sig);
  if (!Number.isFinite(cursor) || cursor < 0) cursor = 0;
  if (cursor >= n) cursor = 0;

  console.log(`[Earnings] cursor=${cursor} n=${n}`);

  const tickers = out.getRange(2, cTicker, n, 1).getValues().flat();
  const existingAsOf = out.getRange(2, cAsOf, n, 1).getValues().flat();
  const existingMo = out.getRange(2, cMo, n, 1).getValues().flat();
  const existingErr = out.getRange(2, cErr, n, 1).getValues().flat();

  const outMo = tickers.map((_, i) => [existingMo[i] ?? ""]);
  const outAsOf = tickers.map((_, i) => [existingAsOf[i] ?? ""]);
  const outErr = tickers.map((_, i) => [existingErr[i] ?? ""]);

  const etfSet = getEtfTickerSet_();
  const cache = CacheService.getScriptCache();
  const TTL = 60 * 60 * 24 * 3;

  for (let i = cursor; i < n; i++) {
    if (allowedRowIdx && !allowedRowIdx.has(i)) continue;

    if (!budget.hasTimeLeft(15000)) {
      runState_SaveCursor_(CURSOR, SIG, sig, i);

      out.getRange(2, cMo, n, 1).setValues(outMo);
      out.getRange(2, cAsOf, n, 1).setValues(outAsOf);
      out.getRange(2, cErr, n, 1).setValues(outErr);
      SpreadsheetApp.flush();

      return false;
    }

    const t = norm_(tickers[i]);
    if (!t) continue;

    if (isEtfTicker_(t, etfSet)) continue;

    const asOf = existingAsOf[i];

    const daysOld = asOf
      ? (new Date() - new Date(asOf)) / (1000 * 60 * 60 * 24)
      : Infinity;

    const needs = !asOf || daysOld > 7;
    if (!needs) continue;

    const cacheKey = `earnmo:${t}`;
    const cached = cache.get(cacheKey);

    if (cached) {
      try {
        const obj = JSON.parse(cached);
        outMo[i] = [obj.mo || "Unknown"];
        outAsOf[i] = [obj.asOf || todayKey];
        outErr[i] = [obj.err || ""];
        continue;
      } catch (_) {}
    }

    let mo = "Unknown";
    let err = "";

    for (const sym of apiSymbolFallbacks(t)) {
      try {
        const rows = fetchFinnhubEarnings_Safe_(sym, apiKey);

        let best = null;

        for (const r of rows) {
          const actual = Number(r && r.actual);
          const estimate = Number(r && r.estimate);

          if (!Number.isFinite(actual) || !Number.isFinite(estimate)) {
            continue;
          }

          best = r;
          break;
        }

        if (!best) {
          mo = "Unknown";
          err = "No earnings actual/estimate";
        } else {
          const actual = Number(best.actual);
          const estimate = Number(best.estimate);

          if (actual > estimate) mo = "Beat";
          else if (actual < estimate) mo = "Miss";
          else mo = "Meet";

          err = "";
        }

        break;

      } catch (e) {
        err = String(e && e.message ? e.message : e);
      }

      safeSleep_(CFG.FINNHUB_MIN_SLEEP_MS || 800, 800);
    }

    outMo[i] = [mo];
    outAsOf[i] = [todayKey];
    outErr[i] = [err];

    cache.put(cacheKey, JSON.stringify({ mo, asOf: todayKey, err }), TTL);

    if (i % 25 === 0) {
      ss.toast(`Earnings (${scope}) ${i}/${n}`, "Refreshing", 3);
    }

    safeSleep_(CFG.FINNHUB_MIN_SLEEP_MS || 800, 800);
  }

  out.getRange(2, cMo, n, 1).setValues(outMo);
  out.getRange(2, cAsOf, n, 1).setValues(outAsOf);
  out.getRange(2, cErr, n, 1).setValues(outErr);
  SpreadsheetApp.flush();

  runState_ClearCursor_(CURSOR, SIG);
  console.log("[Earnings] complete");

  return true;
}

/**
 * Finnhub earnings fetch:
 * - Uses existing fetchFinnhubEarnings_() if present
 * - Otherwise uses direct REST call
 */
function fetchFinnhubEarnings_Safe_(symbol, apiKey) {
  if (typeof fetchFinnhubEarnings_ === "function") {
    return fetchFinnhubEarnings_(symbol, apiKey);
  }

  const base =
    CFG && CFG.FINNHUB_BASE
      ? CFG.FINNHUB_BASE
      : "https://finnhub.io/api/v1";

  const url =
    `${base}/stock/earnings?symbol=${encodeURIComponent(symbol)}` +
    `&token=${encodeURIComponent(apiKey)}`;

  const resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  const code = resp.getResponseCode();
  const text = resp.getContentText() || "";

  if (code !== 200) {
    throw new Error(`Finnhub HTTP ${code}: ${text.slice(0, 160)}`);
  }

  let json = null;

  try {
    json = JSON.parse(text);
  } catch (_) {
    json = null;
  }

  if (!Array.isArray(json)) {
    throw new Error("Finnhub: unexpected response");
  }

  return json;
}
function cleanupCorruptedMomentumCells() {
  cleanupCorruptedMomentumCells_();
}
function cleanupCorruptedMomentumCells_() {
  const ss = SpreadsheetApp.getActive();
  const out = ensureOutSheet_();
  const cols = getHeaderColMap_(out);

  const cTicker = cols.get("Ticker");
  const cRel3 = cols.get("RelStr3M");
  const cRel6 = cols.get("RelStr6M");
  const cVol3 = cols.get("Vol3M");
  const cVolRg = cols.get("VolRegime");

  const lastRow = out.getLastRow();
  if (lastRow < 2) return;

  const n = lastRow - 1;

  const tickers = out.getRange(2, cTicker, n, 1).getValues();
  const rel3 = out.getRange(2, cRel3, n, 1).getValues();
  const rel6 = out.getRange(2, cRel6, n, 1).getValues();
  const vol3 = out.getRange(2, cVol3, n, 1).getValues();
  const volRg = out.getRange(2, cVolRg, n, 1).getValues();

  let fixed = 0;

  function badNumberCell(v) {
    if (v === "" || v === null || typeof v === "undefined") return false;
    if (v instanceof Date) return true;
    return !Number.isFinite(Number(v));
  }

  for (let i = 0; i < n; i++) {
    const ticker = String(tickers[i][0] || "").trim();
    if (!ticker) continue;

    const bad =
      badNumberCell(rel3[i][0]) ||
      badNumberCell(rel6[i][0]) ||
      badNumberCell(vol3[i][0]);

    if (bad) {
      rel3[i][0] = "";
      rel6[i][0] = "";
      vol3[i][0] = "";
      volRg[i][0] = "";
      fixed++;
    }
  }

  out.getRange(2, cRel3, n, 1).setValues(rel3);
  out.getRange(2, cRel6, n, 1).setValues(rel6);
  out.getRange(2, cVol3, n, 1).setValues(vol3);
  out.getRange(2, cVolRg, n, 1).setValues(volRg);

  SpreadsheetApp.flush();

  ss.toast(`Cleaned ${fixed} corrupted Momentum rows.`, "Done", 6);
}
