const Anthropic = require('@anthropic-ai/sdk');
const { config, validateConfig, isPlaceholderValue } = require('./config');

let anthropicClient = null;

function hasUsableAnthropicKey() {
  return !isPlaceholderValue(config.anthropic.apiKey);
}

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

function stripSurroundingQuotes(str) {
  const trimmed = String(str || '').trim();
  if (
    (trimmed.startsWith('"') && trimmed.endsWith('"')) ||
    (trimmed.startsWith("'") && trimmed.endsWith("'"))
  ) {
    return trimmed.slice(1, -1);
  }
  return trimmed;
}

function findTargetInSlides(slideText, findText, slideHint = null) {
  const slides = Array.isArray(slideText) ? slideText : [];
  const needle = stripSurroundingQuotes(findText);
  if (!needle) return null;

  const candidates = slideHint
    ? slides.filter((s) => Number(s.slideNumber) === Number(slideHint))
    : slides;

  for (const slide of candidates) {
    for (const el of slide.elements || []) {
      const text = String(el.text || '');
      const exactIdx = text.indexOf(needle);
      if (exactIdx >= 0) {
        return {
          slide: slide.slideNumber,
          element: el.name,
          find: needle,
        };
      }
      const lowerIdx = text.toLowerCase().indexOf(needle.toLowerCase());
      if (lowerIdx >= 0) {
        return {
          slide: slide.slideNumber,
          element: el.name,
          find: text.slice(lowerIdx, lowerIdx + needle.length),
        };
      }
    }
  }
  return null;
}

function parseReplyLocally(replyText, slideText) {
  const cleaned = String(replyText || '').trim();
  if (!cleaned) {
    throw new Error('Empty reply text received in local mode.');
  }

  if (
    /^(ok|okay|approved?|looks good|lgtm|no changes?|good to go)\b[.,!\s]*(looks good|approved|thanks|thank you)?[.,!\s]*$/i.test(
      cleaned
    )
  ) {
    return { status: 'OK', changes: [] };
  }

  const segments = cleaned
    .split(/\r?\n|;/)
    .map((s) => s.trim())
    .filter(Boolean);

  const changes = [];

  for (const rawSegment of segments) {
    let segment = rawSegment;
    let slideHint = null;

    const slidePrefix = segment.match(/^(?:on\s+)?slide\s+(\d+)\s*[:,]?\s*(.+)$/i);
    if (slidePrefix) {
      slideHint = Number.parseInt(slidePrefix[1], 10);
      segment = slidePrefix[2].trim();
    } else {
      const slideSuffix = segment.match(/^(.+?)\s+on\s+slide\s+(\d+)$/i);
      if (slideSuffix) {
        segment = slideSuffix[1].trim();
        slideHint = Number.parseInt(slideSuffix[2], 10);
      }
    }

    let find = null;
    let replace = null;

    const arrowMatch = segment.match(/^(.+?)\s*->\s*(.+)$/);
    const verbMatch = segment.match(
      /^(?:please\s+)?(?:change|replace|update)\s+(.+?)\s+(?:to|with)\s+(.+)$/i
    );

    if (arrowMatch) {
      find = stripSurroundingQuotes(arrowMatch[1]);
      replace = stripSurroundingQuotes(arrowMatch[2]);
    } else if (verbMatch) {
      find = stripSurroundingQuotes(verbMatch[1]);
      replace = stripSurroundingQuotes(verbMatch[2]);
    }

    if (find && replace !== null) {
      const match = findTargetInSlides(slideText, find, slideHint);
      if (match) {
        changes.push({
          slide: match.slide,
          element: match.element,
          find: match.find,
          replace,
        });
      } else {
        changes.push({
          slide: slideHint || 1,
          find,
          replace,
        });
      }
    }
  }

  if (changes.length === 0) {
    throw new Error(
      `Local reply parser could not extract changes from "${cleaned}". Use "OK" to approve, or e.g. 'change "old text" to "new text"' (or set anthropic.apiKey in config.global.js).`
    );
  }

  return { status: 'CHANGES', changes };
}

function summarizeLocally(changeLog) {
  const entries = Array.isArray(changeLog) ? changeLog : [];
  if (entries.length === 0) {
    return 'No changes were requested during the review cycle. The WSR was approved as drafted.';
  }

  const lines = [];
  for (const entry of entries) {
    const who = entry.reviewer || entry.from || 'Reviewer';
    const items = Array.isArray(entry.changes) ? entry.changes : [];
    for (const c of items) {
      const slideLabel = c.slide ? `Slide ${c.slide}` : 'Slide';
      const elemLabel = c.element ? ` (${c.element})` : '';
      lines.push(`- ${who} — ${slideLabel}${elemLabel}: "${c.find}" -> "${c.replace}"`);
    }
  }

  return lines.length > 0
    ? lines.join('\n')
    : `Completed ${entries.length} revision round(s).`;
}

async function parseReply(replyText, slideText, clientOverride = null) {
  if (!clientOverride && config.mode === 'local' && !hasUsableAnthropicKey()) {
    return parseReplyLocally(replyText, slideText);
  }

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

  if (!clientOverride && config.mode === 'local' && !hasUsableAnthropicKey()) {
    return summarizeLocally(entries);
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
  parseReplyLocally,
  summarizeLocally,
  validateParsedReply,
  tryParseAndValidate,
  setAnthropicClient,
};
