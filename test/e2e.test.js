const assert = require('assert');
const fs = require('fs');
const os = require('os');
const path = require('path');
const test = require('node:test');

const { loadGlobalConfig, validateConfig } = require('../config');
const db = require('../db');
const pptx = require('../pptx');
const llm = require('../llm');
const graph = require('../graph');
const { createAgent } = require('../agent');
const { createSampleWsr } = require('../scripts/create-sample-wsr');

function createTempDir() {
  return fs.mkdtempSync(path.join(os.tmpdir(), 'wsrai-test-'));
}

test('config: loads from config.global.js and validates required fields', () => {
  const tempDir = createTempDir();
  const cfgPath = path.join(tempDir, 'config.global.js');

  try {
    fs.writeFileSync(
      cfgPath,
      `module.exports = {
        azure: { tenantId: 't1', clientId: 'c1', clientSecret: 's1' },
        mail: { agentMailbox: 'a@test.com', userA: 'ua@test.com', userB: 'ub@test.com' },
        anthropic: { apiKey: 'k1', model: 'claude-sonnet-4-20250514' },
        paths: { wsrDir: './custom-wsr', dbPath: './custom.db' },
        cron: { startRunSchedule: '0 8 * * 1', checkRepliesSchedule: '*/5 * * * *', timezone: 'UTC' }
      };`
    );

    const loaded = loadGlobalConfig(cfgPath);
    assert.strictEqual(loaded.azure.tenantId, 't1');
    assert.strictEqual(loaded.mail.userA, 'ua@test.com');
    assert.strictEqual(loaded.anthropic.apiKey, 'k1');
    assert.doesNotThrow(() => validateConfig({}, loaded));

    const emptyCfg = loadGlobalConfig(path.join(tempDir, 'missing.js'));
    assert.doesNotThrow(() => validateConfig({}, emptyCfg));
    assert.throws(() => validateConfig({ requireAzure: true, requireAnthropic: true }, emptyCfg), /config\.global\.js/);
  } finally {
    fs.rmSync(tempDir, { recursive: true, force: true });
  }
});

test('db: initializes runs table, states, and transitions', () => {
  const tempDir = createTempDir();
  const dbPath = path.join(tempDir, 'test.db');

  try {
    db.initDb(dbPath);

    assert.deepStrictEqual(db.STATES, {
      DRAFT_CREATED: 'DRAFT_CREATED',
      WAITING_A: 'WAITING_A',
      WAITING_B: 'WAITING_B',
      DONE: 'DONE',
    });

    const created = db.createRun({
      runId: 'WSR-2026-11-29-TEST',
      weekDate: '2026-11-29',
      state: db.STATES.DRAFT_CREATED,
      currentPptxPath: '/tmp/WSR_2026-11-29_v1.pptx',
      changeLog: [],
    });

    assert.strictEqual(created.state, db.STATES.DRAFT_CREATED);
    assert.strictEqual(db.getActiveRuns().length, 1);

    db.updateRun(created.runId, { state: db.STATES.WAITING_A });
    db.appendChangeLog(created.runId, { reviewer: 'User A', note: 'Updated sprint %' });

    const fetched = db.getRun(created.runId);
    assert.strictEqual(fetched.state, db.STATES.WAITING_A);
    assert.strictEqual(fetched.changeLog.length, 1);

    db.updateRun(created.runId, { state: db.STATES.DONE });
    assert.strictEqual(db.getActiveRuns().length, 0);
  } finally {
    db.closeDb();
    fs.rmSync(tempDir, { recursive: true, force: true });
  }
});

test('pptx: copyLatestWsr copies newest PPTX and applyChanges writes updated version', async () => {
  const tempDir = createTempDir();

  try {
    const samplePath = path.join(tempDir, 'WSR_2026-11-22.pptx');
    await createSampleWsr(samplePath);

    const { copiedPath } = pptx.copyLatestWsr(tempDir, '2026-11-29');
    assert.ok(fs.existsSync(copiedPath));
    assert.ok(path.basename(copiedPath).includes('2026-11-29'));

    const beforeSlides = await pptx.extractSlideText(copiedPath);
    assert.strictEqual(beforeSlides.length, 2);
    assert.ok(
      beforeSlides[0].elements.some((e) => e.text.includes('Sprint 14 Progress: 80% complete'))
    );

    const result = await pptx.applyChanges(copiedPath, [
      {
        slide: 1,
        element: 'ExecutiveSummary',
        find: '80% complete',
        replace: '90% complete',
      },
    ]);

    assert.strictEqual(result.appliedCount, 1);
    assert.ok(fs.existsSync(result.outputPath));
    assert.notStrictEqual(result.outputPath, copiedPath);

    const afterSlides = await pptx.extractSlideText(result.outputPath);
    assert.ok(
      afterSlides[0].elements.some((e) => e.text.includes('Sprint 14 Progress: 90% complete'))
    );
  } finally {
    fs.rmSync(tempDir, { recursive: true, force: true });
  }
});

test('llm: parseReply validates JSON, retries once on invalid JSON, and summarize works', async () => {
  let callCount = 0;
  const mockClientRetrySuccess = {
    messages: {
      create: async () => {
        callCount += 1;
        if (callCount === 1) {
          return { content: [{ type: 'text', text: 'Sure! Here is the JSON: {invalid' }] };
        }
        return {
          content: [
            {
              type: 'text',
              text: JSON.stringify({
                status: 'CHANGES',
                changes: [
                  {
                    slide: 1,
                    element: 'ExecutiveSummary',
                    find: '80% complete',
                    replace: '90% complete',
                  },
                ],
              }),
            },
          ],
        };
      },
    },
  };

  const parsed = await llm.parseReply('Change 80% to 90%', [], mockClientRetrySuccess);
  assert.strictEqual(callCount, 2);
  assert.strictEqual(parsed.status, 'CHANGES');
  assert.strictEqual(parsed.changes.length, 1);

  const mockClientAlwaysBad = {
    messages: {
      create: async () => ({ content: [{ type: 'text', text: '{"status":"MAYBE","changes":[]}' }] }),
    },
  };
  await assert.rejects(
    () => llm.parseReply('Maybe?', [], mockClientAlwaysBad),
    /Failed to parse reply JSON after retry/
  );

  const mockClientSummary = {
    messages: {
      create: async () => ({
        content: [{ type: 'text', text: '- User A updated sprint progress to 90%.' }],
      }),
    },
  };
  const summary = await llm.summarize([{ reviewer: 'User A', changes: [] }], mockClientSummary);
  assert.ok(summary.includes('User A'));
});

test('graph: stripHtmlToText isolates top reply and strips HTML', () => {
  const html =
    '<div>Please change 80% to 95%.</div><br><div>From: agent@example.com Sent: Monday</div><div>Quoted text</div>';
  const text = graph.stripHtmlToText(html);
  assert.strictEqual(text, 'Please change 80% to 95%.');
});

test('e2e workflow: User A CHANGES -> OK, User B CHANGES -> OK, final email, and restart recovery', async () => {
  const tempDir = createTempDir();
  const wsrDir = path.join(tempDir, 'wsr');
  const dbPath = path.join(tempDir, 'wsrai.db');

  try {
    await createSampleWsr(path.join(wsrDir, 'WSR_base.pptx'));
    db.initDb(dbPath);

    const testConfig = {
      azure: { tenantId: 't', clientId: 'c', clientSecret: 's' },
      mail: {
        agentMailbox: 'agent@test.local',
        userA: 'usera@test.local',
        userB: 'userb@test.local',
      },
      anthropic: { apiKey: 'test-key', model: 'test-model' },
      paths: { wsrDir, dbPath },
      cron: { startRunSchedule: '0 9 * * 1', checkRepliesSchedule: '*/2 * * * *', timezone: 'UTC' },
    };

    const sentEmails = [];
    const inboxQueue = [];

    const mockGraph = {
      sendMail: async (to, subject, body, pptxPath) => {
        sentEmails.push({ to, subject, body, pptxPath });
      },
      getUnreadReplies: async (onMessage) => {
        const pending = inboxQueue.splice(0, inboxQueue.length);
        for (const msg of pending) {
          if (onMessage) await onMessage(msg);
        }
        return pending;
      },
    };

    const mockLlm = {
      parseReply: async (replyText) => {
        if (replyText.includes('95%')) {
          return {
            status: 'CHANGES',
            changes: [
              {
                slide: 1,
                element: 'ExecutiveSummary',
                find: '80% complete',
                replace: '95% complete',
              },
            ],
          };
        }
        if (replyText.includes('QA sign-off completed')) {
          return {
            status: 'CHANGES',
            changes: [
              {
                slide: 2,
                element: 'RisksBox',
                find: 'Risk: QA sign-off pending on payment module.',
                replace: 'Risk: None — QA sign-off completed on payment module.',
              },
            ],
          };
        }
        return { status: 'OK', changes: [] };
      },
      summarize: async (changeLog) => {
        return `Total revision rounds: ${changeLog.length}. Updated sprint progress to 95% and resolved QA risk.`;
      },
    };

    const agent = createAgent({
      config: testConfig,
      db,
      graph: mockGraph,
      llm: mockLlm,
      pptx,
      logger: { log: () => {}, warn: () => {}, error: () => {} },
    });

    // 1. startRun()
    const run = await agent.startRun();
    assert.strictEqual(run.state, db.STATES.WAITING_A);
    assert.strictEqual(sentEmails.length, 1);
    assert.strictEqual(sentEmails[0].to, 'usera@test.local');
    assert.ok(sentEmails[0].subject.includes(run.runId));

    // Unexpected sender (User B replying while WAITING_A) should be ignored
    inboxQueue.push({
      id: 'msg-wrong-user',
      subject: `Re: [${run.runId}] WSR`,
      fromEmail: 'userb@test.local',
      bodyText: 'OK',
    });
    const wrongOutcome = await agent.checkReplies();
    assert.strictEqual(wrongOutcome[0].handled, false);
    assert.strictEqual(db.getRun(run.runId).state, db.STATES.WAITING_A);

    // 2. User A sends CHANGES
    inboxQueue.push({
      id: 'msg-a-changes',
      subject: `Re: [${run.runId}] WSR Draft`,
      fromEmail: 'usera@test.local',
      bodyText: 'Please update Sprint 14 progress to 95%.',
    });
    await agent.checkReplies();

    const afterAChanges = db.getRun(run.runId);
    assert.strictEqual(afterAChanges.state, db.STATES.WAITING_A);
    assert.strictEqual(afterAChanges.changeLog.length, 1);
    assert.notStrictEqual(afterAChanges.currentPptxPath, run.currentPptxPath);
    assert.strictEqual(sentEmails.length, 2);
    assert.strictEqual(sentEmails[1].to, 'usera@test.local');
    assert.strictEqual(sentEmails[1].pptxPath, afterAChanges.currentPptxPath);

    // 3. User A sends OK
    inboxQueue.push({
      id: 'msg-a-ok',
      subject: `Re: [${run.runId}] Updated WSR`,
      fromEmail: 'usera@test.local',
      bodyText: 'OK, looks good!',
    });
    await agent.checkReplies();

    const afterAOk = db.getRun(run.runId);
    assert.strictEqual(afterAOk.state, db.STATES.WAITING_B);
    assert.strictEqual(sentEmails.length, 3);
    assert.strictEqual(sentEmails[2].to, 'userb@test.local');
    assert.strictEqual(sentEmails[2].pptxPath, afterAChanges.currentPptxPath);

    // Simulate restart recovery while WAITING_B
    const resumed = await agent.resumePendingRuns();
    assert.strictEqual(resumed.length, 1);
    assert.strictEqual(resumed[0].runId, run.runId);
    assert.strictEqual(resumed[0].state, db.STATES.WAITING_B);

    // 4. User B sends CHANGES
    inboxQueue.push({
      id: 'msg-b-changes',
      subject: `Re: [${run.runId}] WSR Draft`,
      fromEmail: 'userb@test.local',
      bodyText: 'Please update slide 2 risk to say QA sign-off completed on payment module.',
    });
    await agent.checkReplies();

    const afterBChanges = db.getRun(run.runId);
    assert.strictEqual(afterBChanges.state, db.STATES.WAITING_B);
    assert.strictEqual(afterBChanges.changeLog.length, 2);
    assert.strictEqual(sentEmails.length, 4);
    assert.strictEqual(sentEmails[3].to, 'userb@test.local');
    assert.strictEqual(sentEmails[3].pptxPath, afterBChanges.currentPptxPath);

    // 5. User B sends OK -> finalize()
    inboxQueue.push({
      id: 'msg-b-ok',
      subject: `Re: [${run.runId}] Updated WSR`,
      fromEmail: 'userb@test.local',
      bodyText: 'OK, approved.',
    });
    await agent.checkReplies();

    const finalRun = db.getRun(run.runId);
    assert.strictEqual(finalRun.state, db.STATES.DONE);
    assert.strictEqual(sentEmails.length, 5);
    assert.deepStrictEqual(sentEmails[4].to, ['usera@test.local', 'userb@test.local']);
    assert.strictEqual(sentEmails[4].pptxPath, afterBChanges.currentPptxPath);
    assert.ok(sentEmails[4].body.includes('Total revision rounds: 2'));

    // Verify final PPTX contains both User A and User B edits
    const finalSlides = await pptx.extractSlideText(finalRun.currentPptxPath);
    assert.ok(finalSlides[0].elements.some((e) => e.text.includes('95% complete')));
    assert.ok(finalSlides[1].elements.some((e) => e.text.includes('QA sign-off completed')));

    // Verify no pending runs remain after DONE
    const postDoneResumed = await agent.resumePendingRuns();
    assert.strictEqual(postDoneResumed.length, 0);
  } finally {
    db.closeDb();
    fs.rmSync(tempDir, { recursive: true, force: true });
  }
});

test('local mode: runs end-to-end with local mailbox and local parser without Azure or Anthropic keys', async () => {
  const tempDir = createTempDir();
  const wsrDir = path.join(tempDir, 'wsr');
  const dbPath = path.join(tempDir, 'local.db');
  const localMailDir = path.join(tempDir, 'local-mail');
  const appConfig = require('../config').config;

  const origPaths = { ...appConfig.paths };
  const origMode = appConfig.mode;
  const origMail = { ...appConfig.mail };
  const origAnthropic = { ...appConfig.anthropic };

  try {
    await createSampleWsr(path.join(wsrDir, 'WSR_base.pptx'));
    appConfig.mode = 'local';
    appConfig.paths.wsrDir = wsrDir;
    appConfig.paths.dbPath = dbPath;
    appConfig.paths.localMailDir = localMailDir;
    appConfig.mail.agentMailbox = 'wsr-agent@local.test';
    appConfig.mail.userA = 'usera@local.test';
    appConfig.mail.userB = 'userb@local.test';
    appConfig.anthropic.apiKey = 'your-anthropic-api-key';

    db.initDb(dbPath);
    const agent = createAgent({
      logger: { log: () => {}, warn: () => {}, error: () => {} },
    });

    const run = await agent.startRun();
    assert.strictEqual(run.state, db.STATES.WAITING_A);

    graph.dropLocalReply({
      from: 'usera@local.test',
      subject: `Re: [${run.runId}] WSR Draft`,
      body: 'Change "80% complete" to "95% complete"',
    });
    await agent.checkReplies();
    assert.strictEqual(db.getRun(run.runId).changeLog.length, 1);

    graph.dropLocalReply({
      from: 'usera@local.test',
      subject: `Re: [${run.runId}] Updated WSR`,
      body: 'OK',
    });
    await agent.checkReplies();
    assert.strictEqual(db.getRun(run.runId).state, db.STATES.WAITING_B);

    graph.dropLocalReply({
      from: 'userb@local.test',
      subject: `Re: [${run.runId}] WSR Draft`,
      body: 'Approved, looks good!',
    });
    await agent.checkReplies();
    const finalRun = db.getRun(run.runId);
    assert.strictEqual(finalRun.state, db.STATES.DONE);

    const outboxFiles = fs
      .readdirSync(path.join(localMailDir, 'outbox'))
      .filter((f) => f.endsWith('.json'));
    assert.strictEqual(outboxFiles.length, 4);

    const processedFiles = fs.readdirSync(path.join(localMailDir, 'inbox', 'processed'));
    assert.strictEqual(processedFiles.length, 3);
  } finally {
    appConfig.mode = origMode;
    appConfig.paths.wsrDir = origPaths.wsrDir;
    appConfig.paths.dbPath = origPaths.dbPath;
    appConfig.paths.localMailDir = origPaths.localMailDir;
    appConfig.mail.agentMailbox = origMail.agentMailbox;
    appConfig.mail.userA = origMail.userA;
    appConfig.mail.userB = origMail.userB;
    appConfig.anthropic.apiKey = origAnthropic.apiKey;
    db.closeDb();
    fs.rmSync(tempDir, { recursive: true, force: true });
  }
});

