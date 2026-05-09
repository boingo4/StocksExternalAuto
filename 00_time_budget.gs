/******************************
 * 00_time_budget.gs
 *
 * Shared helper for time-budgeted scripts
 ******************************/

/**
 * Creates a time budget tracker to avoid 6-min GAS timeout.
 * @param {number} maxMs - Max allowed runtime (default ~4 min)
 * @returns {{
 *   startMs: number,
 *   budgetMs: number,
 *   elapsedMs: () => number,
 *   remainingMs: () => number,
 *   shouldStop: () => boolean,
 *   hasTimeLeft: (msNeeded: number) => boolean
 * }}
 */
function makeTimeBudget_(maxMs) {
  const DEFAULT_BUDGET_MS = 240000; // 4 minutes
  const MIN_BUDGET_MS = 30000; // never allow dangerously small budgets

  const startMs = Date.now();
  const requested = Number(maxMs);

  const budgetMs = Math.max(
    MIN_BUDGET_MS,
    requested > 0 ? requested : DEFAULT_BUDGET_MS,
  );

  return {
    startMs,
    budgetMs,

    elapsedMs: () => Date.now() - startMs,

    remainingMs: () =>
      Math.max(0, budgetMs - (Date.now() - startMs)),

    shouldStop: () =>
      Date.now() - startMs >= budgetMs,

    hasTimeLeft: (msNeeded) =>
      Date.now() - startMs <= budgetMs - (msNeeded || 0),
  };
}