const Anthropic = require('@anthropic-ai/sdk');
const { config, validateConfig } = require('./config');

let anthropicClient = null;

function getAnthropicClient() {
  if (anthropicClient) return anthropicClient;
  validateConfig({ requireAzure: false, requireAnthropic: true });
  anthropicClient = new Anthropic({ apiKey: config.anthropic.apiKey });
  return anthropicClient;
}

function setAnthropicClient(client) {
  anthropicClient = client;
}

function validateParsedReply(data) {
  if (!data || typeof data !== 'object' || Array.isArray(data)) {
    return { valid: false, reason: 'Response must be a JSON object.' };
  }

  if (data.status !== 'OK' && data.status !== 'CHANGES') {
    return { valid: false, reason: 'Field "status" must be "OK" or "CHANGES".' };
  }

  if (!Array.isArray(data.changes)) {
    return { valid: false, reason: 'Field "changes" must be an array.' };
  }

  if (data.status === 'OK' && data.changes.length > 0) {
    return { valid: false, reason: 'When status is "OK", "changes" must be empty.' };
  }

  if (data.status === 'CHANGES') {
    if (data.changes.length === 0) {
      return { valid: false, reason: 'When status is "CHANGES", "changes" must be non-empty.' };
    }

    for (let i = 0; i < data.changes.length; i += 1) {
      const change = data.changes[i];
      if (!change || typeof change !== 'object') {
        return { valid: false, reason: `changes[${i}] must be an object.` };
      }
      if (
        change.slide !== undefined &&
        (!Number.isInteger(change.slide) || change.slide < 1)
      ) {
        return { valid: false, reason: `changes[${i}].slide must be a positive integer.` };
      }
      if (typeof change.replace !== 'string') {
        return { valid: false, reason: `changes[${i}].replace must be a string.` };
      }
      const hasFind = typeof change.find === 'string' && change.find.length > 0;
      const hasElement = typeof change.element === 'string' && change.element.length > 0;
      if (!hasFind && !hasElement) {
        return {
          valid: false,
          reason: `changes[${i}] must include a non-empty "find" or "element" string.`,
        };
      }
    }
  }

  return { valid: true };
}

function tryParseAndValidate(rawText) {
  if (typeof rawText !== 'string' || rawText.trim().length === 0) {
    return { ok: false, error: 'Empty response from LLM.' };
  }

  // Strip optional markdown code fences if the model wrapped the JSON.
  let cleaned = rawText.trim();
  const fenceMatch = cleaned.match(/^```(?:json)?\s*([\s\S]*?)\s*```$/i);
  if (fenceMatch) {
    cleaned = fenceMatch[1].trim();
  }

  let parsed;
  try {
    parsed = JSON.parse(cleaned);
  } catch (err) {
    return { ok: false, error: `Invalid JSON: ${err.message}` };
  }

  const check = validateParsedReply(parsed);
  if (!check.valid) {
    return { ok: false, error: check.reason };
  }

  return { ok: true, value: parsed };
}

function formatSlideTextForPrompt(slideText) {
  if (typeof slideText === 'string') return slideText;
  return JSON.stringify(slideText, null, 2);
}

function extractTextFromAnthropicMessage(response) {
  const blocks = Array.isArray(response?.content) ? response.content : [];
  return blocks
    .filter((b) => b.type === 'text' && typeof b.text === 'string')
    .map((b) => b.text)
    .join('\n')
    .trim();
}

async function parseReply(replyText, slideText, clientOverride = null) {
  const client = clientOverride || getAnthropicClient();
  const formattedSlides = formatSlideTextForPrompt(slideText);

  const systemPrompt = [
    'You analyze email replies for a Weekly Status Report (WSR) PowerPoint presentation.',
    'Return ONLY valid JSON matching this exact schema, with no extra prose:',
    '{ "status": "OK" | "CHANGES", "changes": [ { "slide": number, "element": string, "find": string, "replace": string } ] }',
    'Rules:',
    '- If the reviewer approves the deck with no requested edits, return { "status": "OK", "changes": [] }.',
    '- If the reviewer asks for edits, return { "status": "CHANGES", "changes": [...] }.',
    '- Each change must reference the exact 1-based "slide" number, exact "element" name from the slide data, exact "find" substring currently on that slide, and the new "replace" string.',
    '- Output raw JSON only.',
  ].join('\n');

  const baseUserPrompt = [
    'Current slide contents:',
    formattedSlides,
    '',
    'Reviewer email reply:',
    replyText,
  ].join('\n');

  const messages = [{ role: 'user', content: baseUserPrompt }];
  let lastError = 'Unknown parse error';

  // Initial attempt + 1 retry if JSON is invalid.
  for (let attempt = 1; attempt <= 2; attempt += 1) {
    const response = await client.messages.create({
      model: config.anthropic.model,
      max_tokens: 1024,
      temperature: 0,
      system: systemPrompt,
      messages,
    });

    const rawText = extractTextFromAnthropicMessage(response);
    const result = tryParseAndValidate(rawText);

    if (result.ok) {
      return result.value;
    }

    lastError = result.error;
    if (attempt === 1) {
      messages.push({ role: 'assistant', content: rawText || '(empty)' });
      messages.push({
        role: 'user',
        content: `Your previous output was invalid (${lastError}). Respond ONLY with valid JSON matching { "status": "OK" | "CHANGES", "changes": [...] }.`,
      });
    }
  }

  throw new Error(`Failed to parse reply JSON after retry: ${lastError}`);
}

async function summarize(changeLog, clientOverride = null) {
  const entries = Array.isArray(changeLog) ? changeLog : [];
  if (entries.length === 0) {
    return 'No changes were requested during the review cycle. The WSR was approved as drafted.';
  }

  const client = clientOverride || getAnthropicClient();
  const response = await client.messages.create({
    model: config.anthropic.model,
    max_tokens: 1024,
    temperature: 0.2,
    system:
      'You summarize Weekly Status Report (WSR) review revisions into a concise, clear final update email summary using bullet points.',
    messages: [
      {
        role: 'user',
        content: `Summarize the following WSR revision log clearly by reviewer and slide:\n\n${JSON.stringify(
          entries,
          null,
          2
        )}`,
      },
    ],
  });

  const text = extractTextFromAnthropicMessage(response);
  if (!text) {
    throw new Error('Anthropic API returned an empty summary.');
  }
  return text;
}

module.exports = {
  parseReply,
  summarize,
  validateParsedReply,
  tryParseAndValidate,
  setAnthropicClient,
};

