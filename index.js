const readline = require('readline');
const cron = require('node-cron');
const { config, validateConfig, isPlaceholderValue } = require('./config');
const { initDb, closeDb, getActiveRuns, getAllRuns } = require('./db');
const { dropLocalReply, getLocalMailDirs } = require('./graph');
const { startRun, checkReplies, resumePendingRuns, buildSubject } = require('./agent');

function printHelp() {
  console.log('\nInteractive local commands:');
  console.log('  start                  Start a new WSR run (copies latest PPTX & emails User A)');
  console.log('  reply a <message>      Simulate a reply email from User A and check replies');
  console.log('  reply b <message>      Simulate a reply email from User B and check replies');
  console.log('  check                  Poll local inbox folder now');
  console.log('  status                 Show all WSR runs in SQLite');
  console.log('  help                   Show this help');
  console.log('  exit                   Stop scheduler and exit\n');
}

function printStatus() {
  const runs = getAllRuns();
  if (runs.length === 0) {
    console.log('[WSRAI] No runs recorded yet.');
    return;
  }
  console.log('');
  for (const r of runs) {
    console.log(
      `- ${r.runId} | week=${r.weekDate} | state=${r.state} | changes=${r.changeLog.length} | pptx=${r.currentPptxPath}`
    );
  }
  console.log('');
}

async function startScheduler(options = {}) {
  validateConfig();
  initDb();

  let isStartingRun = false;
  let isCheckingReplies = false;

  async function safeStartRun() {
    if (isStartingRun) {
      console.warn('[WSRAI] startRun skipped because previous execution is still running.');
      return null;
    }
    isStartingRun = true;
    try {
      return await startRun();
    } catch (err) {
      console.error('[WSRAI] Error in startRun:', err);
      return null;
    } finally {
      isStartingRun = false;
    }
  }

  async function safeCheckReplies() {
    if (isCheckingReplies) {
      console.warn('[WSRAI] checkReplies skipped because previous execution is still running.');
      return [];
    }
    isCheckingReplies = true;
    try {
      return await checkReplies();
    } catch (err) {
      console.error('[WSRAI] Error in checkReplies:', err);
      return [];
    } finally {
      isCheckingReplies = false;
    }
  }

  const llmMode =
    config.mode === 'local' && isPlaceholderValue(config.anthropic.apiKey)
      ? 'local fallback parser'
      : `Anthropic (${config.anthropic.model})`;

  console.log(`[WSRAI] Mode: ${config.mode.toUpperCase()} | Reply parser: ${llmMode}`);
  if (config.mode === 'local') {
    const dirs = getLocalMailDirs();
    console.log(`[WSRAI] Local mailbox folder: ${dirs.root}`);
  }

  // On every start, load runs that are not DONE and continue from their saved state.
  const resumed = await resumePendingRuns();
  console.log(`[WSRAI] Startup complete. Active non-DONE runs loaded: ${resumed.length}`);

  // Immediately poll inbox for any replies received while offline.
  await safeCheckReplies();

  if (options.startNow || process.argv.includes('--start')) {
    await safeStartRun();
  }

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

  let rl = null;

  function shutdown(signal) {
    console.log(`[WSRAI] Received ${signal}, shutting down...`);
    if (rl) rl.close();
    startTask.stop();
    checkTask.stop();
    closeDb();
    process.exit(0);
  }

  if (config.mode === 'local' && process.stdin.isTTY && options.interactive !== false) {
    printHelp();
    rl = readline.createInterface({
      input: process.stdin,
      output: process.stdout,
      prompt: 'wsrai> ',
    });
    rl.prompt();

    rl.on('line', async (line) => {
      const trimmed = line.trim();
      try {
        if (!trimmed) {
          rl.prompt();
          return;
        }
        if (trimmed === 'help') {
          printHelp();
        } else if (trimmed === 'start') {
          await safeStartRun();
        } else if (trimmed === 'check') {
          await safeCheckReplies();
        } else if (trimmed === 'status') {
          printStatus();
        } else if (trimmed === 'exit' || trimmed === 'quit') {
          shutdown('EXIT');
          return;
        } else if (/^reply\s+(a|b)\s+(.+)$/i.test(trimmed)) {
          const match = trimmed.match(/^reply\s+(a|b)\s+(.+)$/i);
          const who = match[1].toLowerCase();
          const body = match[2].trim();
          const active = getActiveRuns();
          if (active.length === 0) {
            console.log('[WSRAI] No active run found. Type "start" first.');
          } else {
            const targetRun = active[active.length - 1];
            const fromEmail = who === 'a' ? config.mail.userA : config.mail.userB;
            const subject = `Re: ${buildSubject(targetRun.runId, targetRun.weekDate)}`;
            dropLocalReply({ from: fromEmail, subject, body });
            await safeCheckReplies();
          }
        } else {
          console.log(`Unknown command: "${trimmed}". Type "help" for commands.`);
        }
      } catch (err) {
        console.error('[WSRAI] Command error:', err.message);
      }
      rl.prompt();
    });
  }

  process.once('SIGINT', () => shutdown('SIGINT'));
  process.once('SIGTERM', () => shutdown('SIGTERM'));

  return { startTask, checkTask, shutdown, safeStartRun, safeCheckReplies };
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
