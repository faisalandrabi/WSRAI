const cron = require('node-cron');
const { config, validateConfig } = require('./config');
const { initDb, closeDb } = require('./db');
const { startRun, checkReplies, resumePendingRuns } = require('./agent');

async function startScheduler() {
  validateConfig({ requireAzure: true, requireAnthropic: true });
  initDb();

  let isStartingRun = false;
  let isCheckingReplies = false;

  async function safeStartRun() {
    if (isStartingRun) {
      console.warn('[WSRAI] startRun skipped because previous execution is still running.');
      return;
    }
    isStartingRun = true;
    try {
      await startRun();
    } catch (err) {
      console.error('[WSRAI] Error in startRun:', err);
    } finally {
      isStartingRun = false;
    }
  }

  async function safeCheckReplies() {
    if (isCheckingReplies) {
      console.warn('[WSRAI] checkReplies skipped because previous execution is still running.');
      return;
    }
    isCheckingReplies = true;
    try {
      await checkReplies();
    } catch (err) {
      console.error('[WSRAI] Error in checkReplies:', err);
    } finally {
      isCheckingReplies = false;
    }
  }

  // On every start, load runs that are not DONE and continue from their saved state.
  const resumed = await resumePendingRuns();
  console.log(`[WSRAI] Startup complete. Active non-DONE runs loaded: ${resumed.length}`);

  // Immediately poll inbox for any replies received while offline.
  await safeCheckReplies();

  const startTask = cron.schedule(
    config.cron.startRunSchedule,
    safeStartRun,
    { timezone: config.cron.timezone }
  );

  const checkTask = cron.schedule(
    config.cron.checkRepliesSchedule,
    safeCheckReplies,
    { timezone: config.cron.timezone }
  );

  console.log(
    `[WSRAI] Scheduled startRun="${config.cron.startRunSchedule}" and checkReplies="${config.cron.checkRepliesSchedule}" (${config.cron.timezone})`
  );

  function shutdown(signal) {
    console.log(`[WSRAI] Received ${signal}, shutting down...`);
    startTask.stop();
    checkTask.stop();
    closeDb();
    process.exit(0);
  }

  process.once('SIGINT', () => shutdown('SIGINT'));
  process.once('SIGTERM', () => shutdown('SIGTERM'));

  return { startTask, checkTask, shutdown };
}

if (require.main === module) {
  startScheduler().catch((err) => {
    console.error('[WSRAI] Fatal startup error:', err);
    closeDb();
    process.exit(1);
  });
}

module.exports = {
  startScheduler,
};

