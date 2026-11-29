const fs = require('fs');
const path = require('path');

const ROOT_DIR = __dirname;
const DEFAULT_GLOBAL_CONFIG_PATH = path.join(ROOT_DIR, 'config.global.js');

function resolvePath(targetPath, fallbackRelative) {
  const raw = targetPath || fallbackRelative;
  return path.isAbsolute(raw) ? raw : path.resolve(ROOT_DIR, raw);
}

function loadGlobalConfig(globalConfigPath = DEFAULT_GLOBAL_CONFIG_PATH) {
  let globalCfg = {};
  if (fs.existsSync(globalConfigPath)) {
    delete require.cache[require.resolve(globalConfigPath)];
    globalCfg = require(globalConfigPath) || {};
  }

  return {
    azure: {
      tenantId: globalCfg.azure?.tenantId || '',
      clientId: globalCfg.azure?.clientId || '',
      clientSecret: globalCfg.azure?.clientSecret || '',
    },
    mail: {
      agentMailbox: globalCfg.mail?.agentMailbox || '',
      userA: globalCfg.mail?.userA || '',
      userB: globalCfg.mail?.userB || '',
    },
    anthropic: {
      apiKey: globalCfg.anthropic?.apiKey || '',
      model: globalCfg.anthropic?.model || 'claude-sonnet-4-20250514',
    },
    paths: {
      wsrDir: resolvePath(globalCfg.paths?.wsrDir, 'wsr'),
      dbPath: resolvePath(globalCfg.paths?.dbPath, path.join('data', 'wsrai.db')),
    },
    cron: {
      startRunSchedule: globalCfg.cron?.startRunSchedule || '0 9 * * 1',
      checkRepliesSchedule: globalCfg.cron?.checkRepliesSchedule || '*/2 * * * *',
      timezone: globalCfg.cron?.timezone || 'UTC',
    },
  };
}

const config = loadGlobalConfig();

function validateConfig(
  { requireAzure = true, requireAnthropic = true } = {},
  targetConfig = config
) {
  const missing = [];

  if (requireAzure) {
    if (!targetConfig.azure?.tenantId) missing.push('azure.tenantId');
    if (!targetConfig.azure?.clientId) missing.push('azure.clientId');
    if (!targetConfig.azure?.clientSecret) missing.push('azure.clientSecret');
    if (!targetConfig.mail?.agentMailbox) missing.push('mail.agentMailbox');
    if (!targetConfig.mail?.userA) missing.push('mail.userA');
    if (!targetConfig.mail?.userB) missing.push('mail.userB');
  }

  if (requireAnthropic && !targetConfig.anthropic?.apiKey) {
    missing.push('anthropic.apiKey');
  }

  if (missing.length > 0) {
    throw new Error(
      `Missing required configuration fields in config.global.js: ${missing.join(', ')}`
    );
  }
}

module.exports = {
  config,
  loadGlobalConfig,
  validateConfig,
  ROOT_DIR,
  DEFAULT_GLOBAL_CONFIG_PATH,
};
