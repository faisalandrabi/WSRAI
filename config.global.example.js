module.exports = {
  // Microsoft Entra ID (Azure AD) App Registration
  azure: {
    tenantId: 'your-tenant-id',
    clientId: 'your-client-id',
    clientSecret: 'your-client-secret',
  },

  // Mailboxes
  mail: {
    agentMailbox: 'wsr-agent@yourdomain.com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',
    userA: 'usera@yourdomain.com',
    userB: 'userb@yourdomain.com',
  },

  // Anthropic API
  anthropic: {
    apiKey: 'your-anthropic-api-key',
    model: 'claude-sonnet-4-20250514',
  },

  // Paths & Scheduling
  paths: {
    wsrDir: './wsr',
    dbPath: './data/wsrai.db',
  },

  cron: {
    startRunSchedule: '0 9 * * 1',
    checkRepliesSchedule: '*/2 * * * *',
    timezone: 'UTC',
  },
};
