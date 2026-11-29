const crypto = require('crypto');
const defaultConfig = require('./config').config;
const defaultDb = require('./db');
const defaultGraph = require('./graph');
const defaultLlm = require('./llm');
const defaultPptx = require('./pptx');

function generateRunId(weekDate) {
  const suffix = crypto.randomBytes(2).toString('hex').toUpperCase();
  return `WSR-${weekDate}-${suffix}`;
}

function buildSubject(runId, weekDate, label = 'Weekly Status Report Review') {
  return `[${runId}] ${label} (${weekDate})`;
}

function extractRunIdFromSubject(subject) {
  if (!subject) return null;
  const bracketMatch = String(subject).match(/\[(WSR-[A-Za-z0-9-]+)\]/i);
  if (bracketMatch) return bracketMatch[1];

  const inlineMatch = String(subject).match(/\b(WSR-\d{4}-\d{2}-\d{2}(?:-[A-Za-z0-9]+)?)\b/i);
  return inlineMatch ? inlineMatch[1] : null;
}

function normalizeEmail(email) {
  return String(email || '').trim().toLowerCase();
}

function createAgent(overrides = {}) {
  const config = overrides.config || defaultConfig;
  const db = overrides.db || defaultDb;
  const graph = overrides.graph || defaultGraph;
  const llm = overrides.llm || defaultLlm;
  const pptx = overrides.pptx || defaultPptx;
  const logger = overrides.logger || console;

  async function sendInitialDraftToUserA(run) {
    const subject = buildSubject(run.runId, run.weekDate, 'WSR Draft for Review (User A)');
    const body = [
      `Hi,`,
      '',
      `Please review the attached Weekly Status Report for ${run.weekDate} (Run ID: ${run.runId}).`,
      'Reply to this email with "OK" / "Approved" if everything looks good, or list the changes you would like made.',
      '',
      'Thanks,',
      'WSR Agent',
    ].join('\n');

    await graph.sendMail(config.mail.userA, subject, body, run.currentPptxPath);
    return db.updateRun(run.runId, { state: db.STATES.WAITING_A });
  }

  async function startRun() {
    const { copiedPath, weekDate } = pptx.copyLatestWsr(config.paths.wsrDir);
    const runId = generateRunId(weekDate);

    const draftRun = db.createRun({
      runId,
      weekDate,
      state: db.STATES.DRAFT_CREATED,
      currentPptxPath: copiedPath,
      changeLog: [],
    });

    const waitingARun = await sendInitialDraftToUserA(draftRun);
    logger.log(`[WSRAI] Started run ${waitingARun.runId} -> ${waitingARun.state}`);
    return waitingARun;
  }

  async function finalize(run) {
    const latestRun = db.getRun(run.runId) || run;
    const summary = await llm.summarize(latestRun.changeLog);
    const subject = buildSubject(latestRun.runId, latestRun.weekDate, 'Final WSR & Summary');
    const body = [
      `Hi both,`,
      '',
      `The Weekly Status Report for ${latestRun.weekDate} (Run ID: ${latestRun.runId}) has been approved by both reviewers.`,
      '',
      'Summary of updates:',
      summary,
      '',
      'The final presentation is attached.',
      '',
      'Thanks,',
      'WSR Agent',
    ].join('\n');

    await graph.sendMail(
      [config.mail.userA, config.mail.userB],
      subject,
      body,
      latestRun.currentPptxPath
    );

    const doneRun = db.updateRun(latestRun.runId, { state: db.STATES.DONE });
    logger.log(`[WSRAI] Finalized run ${doneRun.runId} -> ${doneRun.state}`);
    return { run: doneRun, summary };
  }

  async function handleReviewerReply({ run, reviewerLabel, reviewerEmail, nextEmail, nextState, replyText }) {
    const slideText = await pptx.extractSlideText(run.currentPptxPath);
    const parsed = await llm.parseReply(replyText, slideText);

    if (parsed.status === 'CHANGES') {
      const result = await pptx.applyChanges(run.currentPptxPath, parsed.changes);
      if (result.appliedCount === 0) {
        logger.warn(
          `[WSRAI] Run ${run.runId}: 0 changes matched slide text for ${reviewerLabel}; sending updated check email anyway.`
        );
      }

      const logEntry = {
        timestamp: new Date().toISOString(),
        reviewer: reviewerLabel,
        from: reviewerEmail,
        changes: parsed.changes,
        appliedCount: result.appliedCount,
        pptxPath: result.outputPath,
      };

      const updatedLog = [...run.changeLog, logEntry];
      const updatedRun = db.updateRun(run.runId, {
        currentPptxPath: result.outputPath,
        changeLog: updatedLog,
      });

      const subject = buildSubject(
        updatedRun.runId,
        updatedRun.weekDate,
        `Updated WSR for Review (${reviewerLabel})`
      );
      const body = [
        `Hi,`,
        '',
        `We applied the requested changes to the Weekly Status Report (${updatedRun.runId}).`,
        'Please review the updated attachment and reply with "OK" if approved or request further edits.',
        '',
        'Thanks,',
        'WSR Agent',
      ].join('\n');

      await graph.sendMail(reviewerEmail, subject, body, updatedRun.currentPptxPath);
      logger.log(
        `[WSRAI] Run ${updatedRun.runId}: applied ${result.appliedCount} change(s) from ${reviewerLabel}, re-sent to ${reviewerEmail}`
      );
      return updatedRun;
    }

    // parsed.status === 'OK'
    if (nextState === db.STATES.WAITING_B && nextEmail) {
      const subject = buildSubject(run.runId, run.weekDate, 'WSR Draft for Review (User B)');
      const body = [
        `Hi,`,
        '',
        `User A has approved the Weekly Status Report for ${run.weekDate} (Run ID: ${run.runId}).`,
        'Please review the attached presentation and reply with "OK" if approved, or describe any changes needed.',
        '',
        'Thanks,',
        'WSR Agent',
      ].join('\n');

      await graph.sendMail(nextEmail, subject, body, run.currentPptxPath);
      const updatedRun = db.updateRun(run.runId, { state: db.STATES.WAITING_B });
      logger.log(`[WSRAI] Run ${run.runId}: User A approved -> ${updatedRun.state}`);
      return updatedRun;
    }

    const finalized = await finalize(run);
    return finalized.run;
  }

  async function processSingleMessage(message) {
    const runId = extractRunIdFromSubject(message.subject);
    if (!runId) {
      logger.log(`[WSRAI] Ignoring unread email without Run ID in subject: "${message.subject}"`);
      return { handled: false, reason: 'missing_run_id' };
    }

    const run = db.getRun(runId);
    if (!run) {
      logger.log(`[WSRAI] Ignoring email for unknown run ID: ${runId}`);
      return { handled: false, reason: 'unknown_run' };
    }

    if (run.state === db.STATES.DONE) {
      logger.log(`[WSRAI] Ignoring email for completed run ${runId}`);
      return { handled: false, reason: 'already_done' };
    }

    const sender = normalizeEmail(message.fromEmail);

    if (run.state === db.STATES.WAITING_A) {
      if (sender !== normalizeEmail(config.mail.userA)) {
        logger.warn(
          `[WSRAI] Run ${runId} is WAITING_A; ignoring reply from unexpected sender ${message.fromEmail}`
        );
        return { handled: false, reason: 'unexpected_sender' };
      }

      const updatedRun = await handleReviewerReply({
        run,
        reviewerLabel: 'User A',
        reviewerEmail: config.mail.userA,
        nextEmail: config.mail.userB,
        nextState: db.STATES.WAITING_B,
        replyText: message.bodyText,
      });
      return { handled: true, run: updatedRun };
    }

    if (run.state === db.STATES.WAITING_B) {
      if (sender !== normalizeEmail(config.mail.userB)) {
        logger.warn(
          `[WSRAI] Run ${runId} is WAITING_B; ignoring reply from unexpected sender ${message.fromEmail}`
        );
        return { handled: false, reason: 'unexpected_sender' };
      }

      const updatedRun = await handleReviewerReply({
        run,
        reviewerLabel: 'User B',
        reviewerEmail: config.mail.userB,
        nextEmail: null,
        nextState: db.STATES.DONE,
        replyText: message.bodyText,
      });
      return { handled: true, run: updatedRun };
    }

    logger.log(`[WSRAI] Run ${runId} is in state ${run.state}; skipping email.`);
    return { handled: false, reason: `state_${run.state}` };
  }

  async function checkReplies() {
    const results = [];
    await graph.getUnreadReplies(async (message) => {
      const outcome = await processSingleMessage(message);
      results.push({ messageId: message.id, ...outcome });
    });
    return results;
  }

  async function resumePendingRuns() {
    const activeRuns = db.getActiveRuns();
    const resumed = [];

    for (const run of activeRuns) {
      if (run.state === db.STATES.DRAFT_CREATED) {
        logger.log(`[WSRAI] Resuming DRAFT_CREATED run ${run.runId}: sending initial email to User A`);
        const updated = await sendInitialDraftToUserA(run);
        resumed.push(updated);
      } else {
        logger.log(`[WSRAI] Loaded active run ${run.runId} in state ${run.state}`);
        resumed.push(run);
      }
    }

    return resumed;
  }

  return {
    startRun,
    checkReplies,
    finalize,
    resumePendingRuns,
    processSingleMessage,
  };
}

const defaultAgent = createAgent();

module.exports = {
  createAgent,
  startRun: defaultAgent.startRun,
  checkReplies: defaultAgent.checkReplies,
  finalize: defaultAgent.finalize,
  resumePendingRuns: defaultAgent.resumePendingRuns,
  extractRunIdFromSubject,
  buildSubject,
};

