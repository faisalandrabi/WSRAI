const fs = require('fs');
const path = require('path');
const msal = require('@azure/msal-node');
const { Client } = require('@microsoft/microsoft-graph-client');
const { config, validateConfig } = require('./config');

const GRAPH_SCOPE = 'https://graph.microsoft.com/.default';
const TOKEN_REFRESH_BUFFER_MS = 5 * 60 * 1000;

let msalClient = null;
let cachedToken = null;
let cachedTokenExpiresAt = 0;

function isLocalMode() {
  return config.mode === 'local';
}

function getLocalMailDirs() {
  const root = config.paths.localMailDir;
  const dirs = {
    root,
    inbox: path.join(root, 'inbox'),
    processed: path.join(root, 'inbox', 'processed'),
    outbox: path.join(root, 'outbox'),
    attachments: path.join(root, 'outbox', 'attachments'),
  };
  for (const dir of Object.values(dirs)) {
    if (!fs.existsSync(dir)) {
      fs.mkdirSync(dir, { recursive: true });
    }
  }
  return dirs;
}

function getMsalClient() {
  if (msalClient) return msalClient;
  validateConfig({ requireAzure: true, requireAnthropic: false });

  msalClient = new msal.ConfidentialClientApplication({
    auth: {
      clientId: config.azure.clientId,
      authority: `https://login.microsoftonline.com/${config.azure.tenantId}`,
      clientSecret: config.azure.clientSecret,
    },
  });
  return msalClient;
}

function clearTokenCache() {
  cachedToken = null;
  cachedTokenExpiresAt = 0;
  msalClient = null;
}

async function getToken() {
  if (isLocalMode()) {
    return 'local-mode-token';
  }

  const now = Date.now();
  if (cachedToken && now < cachedTokenExpiresAt - TOKEN_REFRESH_BUFFER_MS) {
    return cachedToken;
  }

  const client = getMsalClient();
  const result = await client.acquireTokenByClientCredential({
    scopes: [GRAPH_SCOPE],
  });

  if (!result || !result.accessToken) {
    throw new Error('Failed to acquire Microsoft Graph access token');
  }

  cachedToken = result.accessToken;
  cachedTokenExpiresAt = result.expiresOn
    ? new Date(result.expiresOn).getTime()
    : now + 55 * 60 * 1000;

  return cachedToken;
}

function getGraphClient() {
  return Client.init({
    authProvider: async (done) => {
      try {
        const token = await getToken();
        done(null, token);
      } catch (err) {
        done(err, null);
      }
    },
  });
}

function normalizeRecipients(to) {
  const list = Array.isArray(to) ? to : [to];
  return list
    .filter(Boolean)
    .map((address) => ({
      emailAddress: { address: String(address).trim() },
    }));
}

function stripHtmlToText(html) {
  if (!html) return '';
  let text = String(html)
    .replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(p|div|li|tr|h[1-6])>/gi, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&#39;/gi, "'");

  // Normalize whitespace per line first so quote markers match cleanly.
  text = text
    .split('\n')
    .map((line) => line.replace(/[ \t]+/g, ' ').trim())
    .join('\n');

  // Trim quoted reply chains when present so the reviewer's new message is isolated.
  const quoteMarkers = [
    /\nFrom:\s.+Sent:/i,
    /\nOn .+wrote:/i,
    /\n_{5,}/,
    /\n-{5,}\s*Original Message\s*-{5,}/i,
  ];
  for (const marker of quoteMarkers) {
    const match = text.search(marker);
    if (match > 0) {
      text = text.slice(0, match);
      break;
    }
  }

  return text
    .split('\n')
    .filter((line, idx, arr) => line.length > 0 || (idx > 0 && arr[idx - 1].length > 0))
    .join('\n')
    .trim();
}

function extractBodyText(message) {
  const contentType = message?.body?.contentType?.toLowerCase() || 'text';
  const rawContent = message?.body?.content || message?.bodyPreview || '';
  if (contentType === 'html') {
    return stripHtmlToText(rawContent);
  }
  return stripHtmlToText(rawContent.replace(/\r\n/g, '\n'));
}

function parseLocalInboxFile(filePath) {
  const ext = path.extname(filePath).toLowerCase();
  const raw = fs.readFileSync(filePath, 'utf8');
  const filename = path.basename(filePath);

  if (ext === '.json') {
    const data = JSON.parse(raw);
    return {
      id: data.id || filename,
      subject: data.subject || '',
      fromEmail: data.fromEmail || data.from || '',
      fromName: data.fromName || '',
      bodyText: stripHtmlToText(String(data.bodyText || data.body || '').replace(/\r\n/g, '\n')),
      receivedDateTime: data.receivedDateTime || new Date().toISOString(),
    };
  }

  // Plain-text email format:
  // From: usera@local.test
  // Subject: Re: [WSR-...]
  //
  // Body text...
  const normalized = raw.replace(/\r\n/g, '\n');
  const splitIdx = normalized.indexOf('\n\n');
  const headerPart = splitIdx >= 0 ? normalized.slice(0, splitIdx) : '';
  const bodyPart = splitIdx >= 0 ? normalized.slice(splitIdx + 2) : normalized;

  const headers = {};
  for (const line of headerPart.split('\n')) {
    const colonIdx = line.indexOf(':');
    if (colonIdx > 0) {
      const key = line.slice(0, colonIdx).trim().toLowerCase();
      const val = line.slice(colonIdx + 1).trim();
      headers[key] = val;
    }
  }

  return {
    id: filename,
    subject: headers.subject || '',
    fromEmail: headers.from || '',
    fromName: headers.name || '',
    bodyText: stripHtmlToText(bodyPart),
    receivedDateTime: new Date().toISOString(),
  };
}

function dropLocalReply({ from, subject, body, name = '' }) {
  const dirs = getLocalMailDirs();
  const stamp = `${Date.now()}-${Math.random().toString(16).slice(2, 8)}`;
  const filePath = path.join(dirs.inbox, `reply-${stamp}.json`);
  const payload = {
    id: `local-${stamp}`,
    fromEmail: from,
    fromName: name,
    subject,
    bodyText: body,
    receivedDateTime: new Date().toISOString(),
  };
  fs.writeFileSync(filePath, JSON.stringify(payload, null, 2), 'utf8');
  return filePath;
}

async function sendLocalMail(to, subject, body, pptxPath = null) {
  const dirs = getLocalMailDirs();
  const recipients = (Array.isArray(to) ? to : [to]).filter(Boolean).map(String);
  const stamp = `${Date.now()}-${Math.random().toString(16).slice(2, 6)}`;

  let copiedAttachment = null;
  if (pptxPath) {
    if (!fs.existsSync(pptxPath)) {
      throw new Error(`Attachment PPTX file not found: ${pptxPath}`);
    }
    const attachName = `${stamp}_${path.basename(pptxPath)}`;
    copiedAttachment = path.join(dirs.attachments, attachName);
    fs.copyFileSync(pptxPath, copiedAttachment);
  }

  const outboxFile = path.join(dirs.outbox, `mail-${stamp}.json`);
  const payload = {
    id: `outbox-${stamp}`,
    timestamp: new Date().toISOString(),
    from: config.mail.agentMailbox,
    to: recipients,
    subject,
    body,
    pptxPath: pptxPath || null,
    archivedAttachment: copiedAttachment,
  };

  fs.writeFileSync(outboxFile, JSON.stringify(payload, null, 2), 'utf8');
  const attachNote = pptxPath ? ` [attachment: ${path.basename(pptxPath)}]` : '';
  console.log(`[LOCAL MAIL -> ${recipients.join(', ')}] ${subject}${attachNote}`);
  return payload;
}

async function sendMail(to, subject, body, pptxPath = null) {
  if (isLocalMode()) {
    return sendLocalMail(to, subject, body, pptxPath);
  }

  validateConfig({ requireAzure: true, requireAnthropic: false });
  const client = getGraphClient();
  const mailbox = encodeURIComponent(config.mail.agentMailbox);

  const message = {
    subject,
    body: {
      contentType: 'Text',
      content: body,
    },
    toRecipients: normalizeRecipients(to),
  };

  if (pptxPath) {
    if (!fs.existsSync(pptxPath)) {
      throw new Error(`Attachment PPTX file not found: ${pptxPath}`);
    }
    const contentBytes = fs.readFileSync(pptxPath).toString('base64');
    message.attachments = [
      {
        '@odata.type': '#microsoft.graph.fileAttachment',
        name: path.basename(pptxPath),
        contentType:
          'application/vnd.openxmlformats-officedocument.presentationml.presentation',
        contentBytes,
      },
    ];
  }

  await client.api(`/users/${mailbox}/sendMail`).post({
    message,
    saveToSentItems: true,
  });
}

async function markMessageAsRead(messageId) {
  if (isLocalMode()) {
    return;
  }
  const client = getGraphClient();
  const mailbox = encodeURIComponent(config.mail.agentMailbox);
  await client.api(`/users/${mailbox}/messages/${encodeURIComponent(messageId)}`).patch({
    isRead: true,
  });
}

async function getLocalUnreadReplies(onMessage = null) {
  const dirs = getLocalMailDirs();
  const entries = fs
    .readdirSync(dirs.inbox, { withFileTypes: true })
    .filter(
      (entry) =>
        entry.isFile() &&
        (entry.name.toLowerCase().endsWith('.json') || entry.name.toLowerCase().endsWith('.txt'))
    )
    .sort((a, b) => a.name.localeCompare(b.name));

  const normalized = [];

  for (const entry of entries) {
    const fullPath = path.join(dirs.inbox, entry.name);
    const item = parseLocalInboxFile(fullPath);

    if (typeof onMessage === 'function') {
      await onMessage(item);
    }

    const processedPath = path.join(dirs.processed, entry.name);
    fs.renameSync(fullPath, processedPath);
    normalized.push(item);
  }

  return normalized;
}

async function getUnreadReplies(onMessage = null) {
  if (isLocalMode()) {
    return getLocalUnreadReplies(onMessage);
  }

  validateConfig({ requireAzure: true, requireAnthropic: false });
  const client = getGraphClient();
  const mailbox = encodeURIComponent(config.mail.agentMailbox);

  const response = await client
    .api(`/users/${mailbox}/mailFolders/inbox/messages?$filter=isRead eq false`)
    .select('id,subject,from,body,bodyPreview,receivedDateTime,isRead')
    .orderby('receivedDateTime asc')
    .top(50)
    .get();

  const rawMessages = Array.isArray(response?.value) ? response.value : [];
  const normalized = [];

  for (const msg of rawMessages) {
    const item = {
      id: msg.id,
      subject: msg.subject || '',
      fromEmail: msg.from?.emailAddress?.address || '',
      fromName: msg.from?.emailAddress?.name || '',
      bodyText: extractBodyText(msg),
      receivedDateTime: msg.receivedDateTime || null,
    };

    if (typeof onMessage === 'function') {
      await onMessage(item);
    }

    await markMessageAsRead(item.id);
    normalized.push(item);
  }

  return normalized;
}

module.exports = {
  getToken,
  clearTokenCache,
  sendMail,
  getUnreadReplies,
  markMessageAsRead,
  stripHtmlToText,
  dropLocalReply,
  getLocalMailDirs,
};
