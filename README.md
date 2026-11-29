# WSRAI — Weekly Status Report Review Agent

Automated Node.js agent that manages the weekly PowerPoint status report review workflow, using `pptx-automizer` to update slides, SQLite (`better-sqlite3`) for state persistence, and either a local file-based mailbox (`mode: 'local'`) or Microsoft 365 Graph (`mode: 'graph'`).

## Modules

- `config.js` — Loads and validates configuration from `config.global.js`
- `db.js` — SQLite (`better-sqlite3`) persistence for `runs` and states (`DRAFT_CREATED`, `WAITING_A`, `WAITING_B`, `DONE`)
- `graph.js` — Mail transport: local mailbox (`./local-mail`) in `local` mode, or Microsoft Graph + `@azure/msal-node` in `graph` mode
- `llm.js` — Anthropic SDK (`parseReply` with JSON validation & 1 retry, `summarize`) with deterministic local fallback when no API key is configured in `local` mode
- `pptx.js` — `copyLatestWsr()`, `extractSlideText()`, `applyChanges()` using `pptx-automizer`
- `agent.js` — `startRun()`, `checkReplies()`, `finalize()`, `resumePendingRuns()`
- `index.js` — `node-cron` scheduler, startup recovery, and interactive CLI in local mode

## Running Locally (No Azure Required)

`config.global.js` defaults to `mode: 'local'`, which writes outgoing emails/attachments to `./local-mail/outbox/` and reads replies from `./local-mail/inbox/`.

```bash
npm test
npm start
```

When running `npm start` in a terminal (`mode: 'local'`), you can type commands interactively:
- `start` — start a new WSR run (`WSR_sample.pptx` -> emails User A)
- `reply a change "80% complete" to "95% complete"` — simulate a User A revision request
- `reply a OK` — simulate User A approval (forwards to User B)
- `reply b OK` — simulate User B approval (finalizes and emails both users)
- `status` — inspect runs in SQLite

You can also pass `--start` (`node index.js --start`) to kick off a run immediately on launch. If you add a real `anthropic.apiKey` in `config.global.js`, `local` mode uses Claude for reply parsing and summaries while still keeping mail local.

## Microsoft Entra ID Setup (Optional, `mode: 'graph'`)

1. Open **Microsoft Entra admin center** -> **App registrations** -> **New registration**.
2. Go to **API permissions** -> **Add a permission** -> **Microsoft Graph** -> **Application permissions**.
3. Add `Mail.Send` and `Mail.ReadWrite`.
4. Click **Grant admin consent** for your tenant.
5. Create a **Client secret** under **Certificates & secrets**.
6. In `config.global.js` (see `config.global.example.js`), set `mode: 'graph'` and fill in `azure.*`, `mail.*`, and `anthropic.apiKey`.

## Running with PM2

```bash
pm2 start index.js --name wsrai
pm2 save
pm2 startup
```

> On Windows, `pm2 startup` is not natively supported by PM2; use Task Scheduler or `pm2-windows-startup` / NSSM to auto-start PM2 on boot.
