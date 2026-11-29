# WSRAI — Weekly Status Report Review Agent

Automated Node.js agent that manages the weekly PowerPoint status report review workflow over Microsoft 365 email, using Anthropic Claude to interpret reviewer replies and `pptx-automizer` to update slides.

## Modules

- `config.js` — Loads and validates configuration from `config.global.js`
- `db.js` — SQLite (`better-sqlite3`) persistence for `runs` and states (`DRAFT_CREATED`, `WAITING_A`, `WAITING_B`, `DONE`)
- `graph.js` — Microsoft Graph client (`@azure/msal-node` token caching, `sendMail`, `getUnreadReplies`)
- `llm.js` — Anthropic SDK (`parseReply` with JSON validation & 1 retry, `summarize`)
- `pptx.js` — `copyLatestWsr()`, `extractSlideText()`, `applyChanges()` using `pptx-automizer`
- `agent.js` — `startRun()`, `checkReplies()`, `finalize()`, `resumePendingRuns()`
- `index.js` — `node-cron` scheduler and startup recovery

## Microsoft Entra ID Setup

1. Open **Microsoft Entra admin center** -> **App registrations** -> **New registration**.
2. Go to **API permissions** -> **Add a permission** -> **Microsoft Graph** -> **Application permissions**.
3. Add `Mail.Send` and `Mail.ReadWrite`.
4. Click **Grant admin consent** for your tenant.
5. Create a **Client secret** under **Certificates & secrets**.
6. Copy the **Tenant ID**, **Client ID**, **Client Secret**, agent mailbox, User A email, User B email, and your Anthropic API key into `config.global.js` (see `config.global.example.js`).

## Running with PM2

```bash
npm test
node scripts/create-sample-wsr.js
pm2 start index.js --name wsrai
pm2 save
pm2 startup
```

> On Windows, `pm2 startup` is not natively supported by PM2; use Task Scheduler or `pm2-windows-startup` / NSSM to auto-start PM2 on boot.

