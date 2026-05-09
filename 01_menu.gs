/******************************
 * 01_menu.gs
 ******************************/

function onOpen(e) {
  try {
    const ui = SpreadsheetApp.getUi();

    ui.createMenu("External Auto")
      .addItem("Refresh All Recommended", "refreshAllRecommended_")
      .addSeparator()
      .addItem("Rebuild External_Auto Only", "runFullExternalAutoRebuild")
      .addItem("Refresh Active Buy Lists Only", "refreshActiveBuyListsOnly_")
      .addSeparator()
      .addItem("TickerMap: Add missing tickers", "tickerMap_AddMissingFromEngine")
      .addItem("TickerMap: Fill/repair from Finnhub", "tickerMap_HardenedFill_FromFinnhub")
      .addItem("TickerMap: Re-verify Exchange", "tickerMap_ReverifyAndRepair_Exchange")
      .addSeparator()
      .addItem("Set Finnhub API Key", "setFinnhubApiKey_")
      .addItem("Set Twelve Data API Key", "setTwelveDataApiKey_")
      .addSeparator()
      .addItem("Debug: Show Active Sync Stats", "debugActiveBuySync_")
      .addItem("Utility: Trim trailing blank rows", "externalAuto_TrimTrailingBlankRows_")
      .addItem("Utility: Clean ETF Finnhub fields", "cleanupEtfFinnhubFields")
      .addToUi();

  } catch (err) {
    // Silent fail for onOpen
  }
}

function runFullExternalAutoRebuild() {
  const ss = SpreadsheetApp.getActive();

  ss.toast("Rebuilding External_Auto...", "Running", 5);

  rebuildExternalAuto_Full_();

  ss.toast("External_Auto rebuild complete.", "Done", 5);
}

function refreshAllRecommended_() {
  const ss = SpreadsheetApp.getActive();

  ss.toast("Rebuilding External_Auto...", "Running", 5);
  rebuildExternalAuto_Full_();

  ss.toast("Starting Analyst Ratings refresh...", "Running", 5);
  refreshAnalystRatingsFinnhub_UnknownOrNotToday();

  ss.toast("Starting Trend refresh...", "Running", 5);
  refreshTrend_TwelveData_ErrOrNotToday();

  ss.toast("Starting Analyst Revisions refresh...", "Running", 5);
  refreshAnalystRevisions_FinnhubScoreDelta();

  ss.toast("Starting Momentum Pack refresh...", "Running", 5);
  refreshMomentumPack();

  SpreadsheetApp.getUi().alert(
    "Refresh jobs started.\n\nSome modules may continue automatically in the background via continuation triggers."
  );
}

function refreshActiveBuyListsOnly_() {
  const ss = SpreadsheetApp.getActive();

  ss.toast("Rebuilding External_Auto...", "Running", 5);
  rebuildExternalAuto_Full_();

  callIfExistsOrFallback_(
    "refreshAnalystRatingsFinnhub_ActiveBuy_UnknownOrNotToday",
    refreshAnalystRatingsFinnhub_UnknownOrNotToday,
    "Analyst Ratings (Active-only wrapper missing; ran full instead)"
  );

  callIfExistsOrFallback_(
    "refreshTrend_TwelveData_ActiveBuy_ErrOrNotToday",
    refreshTrend_TwelveData_ErrOrNotToday,
    "Trend (Active-only wrapper missing; ran full instead)"
  );

  callIfExistsOrFallback_(
    "refreshAnalystRevisions_ActiveBuy_FinnhubScoreDelta",
    refreshAnalystRevisions_FinnhubScoreDelta,
    "Score Delta (Active-only wrapper missing; ran full instead)"
  );

  callIfExistsOrFallback_(
    "refreshMomentumPack_ActiveBuy",
    refreshMomentumPack,
    "Momentum Pack (Active-only wrapper missing; ran full instead)"
  );

  SpreadsheetApp.getUi().alert(
    "Active buy refresh jobs started.\n\nSome modules may continue automatically in the background via continuation triggers."
  );
}

function callIfExistsOrFallback_(fnName, fallbackFn, warnToast) {
  const ss = SpreadsheetApp.getActive();

  try {
    const f =
      typeof globalThis !== "undefined" ? globalThis[fnName] : this[fnName];

    if (typeof f === "function") {
      f();
      return;
    }
  } catch (_) {
    // ignore and fallback
  }

  try {
    if (typeof fallbackFn === "function") {
      fallbackFn();
    }

    if (warnToast) {
      ss.toast(String(warnToast), "Notice", 6);
    }

  } catch (e) {
    ss.toast(
      `Error in ${fnName}: ${String(e && e.message ? e.message : e)}`,
      "Error",
      8
    );

    throw e;
  }
}

function refreshAnalystRatingsFinnhub_ActiveBuy_UnknownOrNotToday() {
  callIfExistsOrFallback_(
    "refreshAnalystRatingsFinnhub_Impl_ActiveBuy",
    refreshAnalystRatingsFinnhub_UnknownOrNotToday,
    "Active-only Analyst wrapper missing; ran full instead"
  );
}

function refreshTrend_TwelveData_ActiveBuy_ErrOrNotToday() {
  callIfExistsOrFallback_(
    "refreshTrend_TwelveData_ActiveBuy_ErrOrNotToday_Impl_",
    refreshTrend_TwelveData_ErrOrNotToday,
    "Active-only Trend wrapper missing; ran full instead"
  );
}

function refreshAnalystRevisions_ActiveBuy_FinnhubScoreDelta() {
  callIfExistsOrFallback_(
    "refreshAnalystRevisions_FinnhubScoreDelta_ActiveBuy",
    refreshAnalystRevisions_FinnhubScoreDelta,
    "Active-only ScoreDelta wrapper missing; ran full instead"
  );
}
