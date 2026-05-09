/******************************
 * 08_score_delta.gs
 ******************************/

function refreshAnalystRevisions_FinnhubScoreDelta() {
  refreshAnalystRevisions_FinnhubScoreDelta_Impl_({});
}

/**
 * Convenience: Active Buy lists only
 */
function refreshAnalystRevisions_FinnhubScoreDelta_ActiveBuy() {
  const tickers = getActiveBuyTickers_();

  refreshAnalystRevisions_FinnhubScoreDelta_Impl_({
    tickers,
  });
}

/**
 * Auto-resume wrapper
 */
function autoResumeScoreDeltaRefresh_() {
  refreshAnalystRevisions_FinnhubScoreDelta();
}

/**
 * Schedule continuation trigger
 */
function scheduleScoreDeltaContinuation_() {
  const fn = "autoResumeScoreDeltaRefresh_";

  ScriptApp.getProjectTriggers()
    .filter((t) => t.getHandlerFunction() === fn)
    .forEach((t) => ScriptApp.deleteTrigger(t));

  ScriptApp.newTrigger(fn)
    .timeBased()
    .after(125000)
    .create();
}

/**
 * Score-delta refresh with optional ticker scoping.
 *
 * opts:
 *  - tickers?: string[]
 */
function refreshAnalystRevisions_FinnhubScoreDelta_Impl_(opts) {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();

  const todayKey = Utilities.formatDate(
    new Date(),
    tz,
    "yyyy-MM-dd",
  );

  const apiKey = getFinnhubKey_();
  const apiSymbolFallbacks = makeApiSymbolResolver_();

  const out = ensureOutSheet_();
  const cols = getHeaderColMap_(out);

  const cTicker = cols.get("Ticker");
  const cScore = cols.get("Score");
  const cAsOf = cols.get("AsOf");

  const cRevs = cols.get("AnalystRevisions");
  const cRevsAsOf = cols.get("RevisionsAsOf");
  const cRevsErr = cols.get("RevisionsError");

  const cPrevScore = cols.get("PrevScore");
  const cDelta = cols.get("ScoreDelta");

  const lastRow = out.getLastRow();

  if (lastRow < 2) {
    SpreadsheetApp.getUi().alert(
      "External_Auto is empty.",
    );

    return;
  }

  const filterSet =
    opts &&
    Array.isArray(opts.tickers) &&
    opts.tickers.length
      ? new Set(opts.tickers.map(norm_).filter(Boolean))
      : null;

  const numRows = lastRow - 1;

  const tickers = out
    .getRange(2, cTicker, numRows, 1)
    .getValues()
    .flat()
    .map(norm_);

  const scores = out
    .getRange(2, cScore, numRows, 1)
    .getValues()
    .flat();

  const prevScores = out
    .getRange(2, cPrevScore, numRows, 1)
    .getValues()
    .flat();

  const revAsOf = out
    .getRange(2, cRevsAsOf, numRows, 1)
    .getValues()
    .flat();

  const revVals = out
    .getRange(2, cRevs, numRows, 1)
    .getValues()
    .flat()
    .map((v) => String(v || "").trim());

  const etfSet = getEtfTickerSet_();
  const targets = [];

  for (let i = 0; i < tickers.length; i++) {
    const t = tickers[i];

    if (!t) {
      continue;
    }

    if (filterSet && !filterSet.has(t)) {
      continue;
    }

    if (isEtfTicker_(t, etfSet)) {
      continue;
    }

    const isUnknown =
      revVals[i] === "" ||
      revVals[i] === "Unknown";

    const key = dateKey_(revAsOf[i], tz);

    const notToday =
      !key || key !== todayKey;

    if (isUnknown || notToday) {
      targets.push(i + 2);
    }
  }

  if (!targets.length) {
    SpreadsheetApp.getUi().alert(
      "No Score-Delta rows need refresh.",
    );

    return;
  }

  // Continuation setup
  const budget = makeTimeBudget_(240000);

  const CURSOR_KEY = "SCORE_DELTA_CURSOR";
  const SIG_KEY = "SCORE_DELTA_SIG";

  const sig =
    "score_delta_" +
    todayKey +
    (filterSet ? "_scoped" : "");

  let cursor = runState_LoadCursor_(
    CURSOR_KEY,
    SIG_KEY,
    sig,
  );

  const now = new Date();

  for (let k = cursor; k < targets.length; k++) {
    if (!budget.hasTimeLeft(15000)) {
      runState_SaveCursor_(
        CURSOR_KEY,
        SIG_KEY,
        sig,
        k,
      );

      scheduleScoreDeltaContinuation_();

      ss.toast(
        `Score Delta paused at ${k}/${targets.length}. Auto-resume scheduled.`,
        "Paused",
        6,
      );

      return;
    }

    const row = targets[k];
    const idx = row - 2;

    const t = tickers[idx];

    if (!t) {
      continue;
    }

    if (k % 20 === 0) {
      ss.toast(
        `Score Delta: ${k}/${targets.length}`,
        "Refreshing",
        3,
      );
    }

    let score = toNumOrNaN_(scores[idx]);
    let lastErr = "";

    // Missing/non-numeric score -> fetch Finnhub
    if (!Number.isFinite(score)) {
      let rec = null;

      for (const sym of apiSymbolFallbacks(t)) {
        try {
          rec = fetchFinnhubRecommendation_(
            sym,
            apiKey,
          );

          lastErr = "";

          break;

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

      if (rec && rec.length) {
        const latest = rec
          .slice()
          .sort(
            (a, b) =>
              new Date(b.period) -
              new Date(a.period),
          )[0];

        const strongBuy = Number(
          latest.strongBuy || 0,
        );

        const buy = Number(
          latest.buy || 0,
        );

        const hold = Number(
          latest.hold || 0,
        );

        const sell = Number(
          latest.sell || 0,
        );

        const strongSell = Number(
          latest.strongSell || 0,
        );

        const { score100 } =
          finnhubScoreAndLabel_({
            strongBuy,
            buy,
            hold,
            sell,
            strongSell,
          });

        const newScore =
          toNumOrNaN_(score100);

        if (Number.isFinite(newScore)) {
          score = newScore;
        } else {
          out
            .getRange(row, cRevs, 1, 3)
            .setValues([
              [
                "Unknown",
                now,
                "Invalid score calculation",
              ],
            ]);

          continue;
        }
      } else {
        out
          .getRange(row, cRevs, 1, 3)
          .setValues([
            [
              "Unknown",
              now,
              lastErr || "No Finnhub data",
            ],
          ]);

        continue;
      }
    }

    const prev =
      toNumOrNaN_(prevScores[idx]);

    // Old-scale protection
    if (
      Number.isFinite(prev) &&
      prev > 100
    ) {
      out.getRange(row, cPrevScore).setValue(score);
      out.getRange(row, cDelta).setValue("NA");
      out.getRange(row, cRevs).setValue("Baseline reseeded (scale)");
      out.getRange(row, cRevsAsOf).setValue(now);
      out.getRange(row, cRevsErr).setValue("");

      continue;
    }

    // Initial baseline seed
    if (!Number.isFinite(prev)) {
      out.getRange(row, cPrevScore).setValue(score);
      out.getRange(row, cDelta).setValue("NA");
      out.getRange(row, cRevs).setValue("Baseline seeded");
      out.getRange(row, cRevsAsOf).setValue(now);
      out.getRange(row, cRevsErr).setValue("");

      continue;
    }

    const delta = score - prev;

    let label = "Flat";

    if (delta >= 10) {
      label = "Strong Up";
    } else if (delta >= 5) {
      label = "Up";
    } else if (delta <= -10) {
      label = "Strong Down";
    } else if (delta <= -5) {
      label = "Down";
    }

    out.getRange(row, cDelta).setValue(delta);
    out.getRange(row, cRevs).setValue(label);
    out.getRange(row, cRevsAsOf).setValue(now);
    out.getRange(row, cRevsErr).setValue("");
    out.getRange(row, cPrevScore).setValue(score);

    // Update PrevScore separately
    out
      .getRange(row, cPrevScore)
      .setValue(score);

    safeSleep_(
      CFG.FINNHUB_BASE_SLEEP_MS,
      CFG.FINNHUB_MIN_SLEEP_MS,
    );

    if ((k + 1) % 20 === 0) {
      SpreadsheetApp.flush();
    }
  }

  runState_ClearCursor_(
    CURSOR_KEY,
    SIG_KEY,
  );

  ss.toast(
    `Score-delta refresh complete (${targets.length} rows).`,
    "Done",
    5,
  );
}
