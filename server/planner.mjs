/**
 * Planning service — ppt-master's most valuable idea, reimplemented as prompts.
 *
 * ppt-master's Strategist stage is *not* a program: it is `strategist.md`, a
 * Markdown procedure the agent reads and follows. There is nothing to "call".
 * What can be borrowed is the methodology, so this module turns its two-stage
 * contract into two LLM calls:
 *
 *   Stage 1 — communication contract: audience, objective, core message,
 *             delivery context, and the free-design vs template decision.
 *   Stage 2 — three concrete directions, then one page roster.
 *
 * The two-stage split matters: ppt-master blocks on purpose at each gate so the
 * model never plans a roster before the brief is agreed. This service returns
 * each stage separately for the same reason.
 *
 * Everything the model returns is treated as untrusted and normalised.
 */
import { config, llmConfigured } from './config.mjs';

const STAGE1_PROMPT = `You are a senior presentation strategist. Before any slide is designed, pin down the communication contract.

Return JSON only, no commentary, no code fences:
{
  "audience": "who is in the room, and what they already know",
  "objective": "what the deck must achieve",
  "core_message": "the single sentence they should remember",
  "delivery": "live | read | presented-and-left-behind",
  "tone": "three adjectives",
  "suggested_pages": 4,
  "design_mode": "free_design | template",
  "reasoning": "one short paragraph on why this shape fits"
}

Rules:
- Infer from the request; do not ask questions.
- suggested_pages is an integer between 4 and 20.
- design_mode is "template" only when the user asked for a house style or named a brand;
  otherwise "free_design".
- Write all values in the same language the user used.`;

const STAGE2_PROMPT = `You are a senior presentation strategist. A communication contract is already agreed.
Produce three genuinely different structural directions, then recommend one page roster.

Return JSON only, no commentary, no code fences:
{
  "directions": [
    {"name": "short name", "premise": "the argument shape in one sentence", "when_best": "what situation this wins in"},
    {"name": "...", "premise": "...", "when_best": "..."},
    {"name": "...", "premise": "...", "when_best": "..."}
  ],
  "recommended": 0,
  "roster": [
    {"kind": "cover", "title": "Deck title", "subtitle": "optional"},
    {"kind": "section", "title": "Section name", "index": 1},
    {"kind": "stats", "title": "Slide title", "job": "...", "stats": [{"value": "1.2x", "label": "short label"}]},
    {"kind": "cards", "title": "Slide title", "job": "...", "cards": [{"title": "Card", "body": "one sentence"}]},
    {"kind": "chart", "title": "Slide title", "job": "...", "chartType": "column",
     "data": {"labels": ["Q1", "Q2"], "series": [{"name": "Revenue", "values": [22, 26]}]}},
    {"kind": "table", "title": "Slide title", "job": "...", "columns": ["A", "B"], "rows": [["1", "2"]]},
    {"kind": "compare", "title": "Slide title", "job": "...",
     "left": {"title": "Option A", "points": ["..."]}, "right": {"title": "Option B", "points": ["..."]}},
    {"kind": "timeline", "title": "Slide title", "job": "...", "steps": [{"title": "Phase", "body": "one sentence"}]},
    {"kind": "bullets", "title": "Slide title", "job": "...", "bullets": ["point"]},
    {"kind": "paragraphs", "title": "Slide title", "job": "...", "paragraphs": ["a full sentence"]},
    {"kind": "quote", "title": "Attribution", "text": "the takeaway"},
    {"kind": "ending", "title": "Thank you"}
  ]
}

Rules:
- Exactly 3 directions. They must differ in ARGUMENT, not in styling.
- "recommended" is the index of the one you would pick, as an integer.
- The roster must start with cover and end with ending.
- Each roster entry has a "job": what that page must accomplish. This is the field
  the page designer will be judged against, so make it specific.
- Choose the page kind that fits the job. Use "stats" for headline numbers,
  "cards" for parallel ideas, "chart" when the argument needs a trend, "table"
  for detail, "compare" for trade-offs and "timeline" for phased plans. Fall
  back to "bullets" only when nothing else fits — a roster of bullet pages is a
  failed roster.
- "chartType" is "column" or "bar" only; 3-8 labels, 1-2 series, numeric values.
- At most 6 bullets per page; keep bullets under 20 words.
- Never invent precise statistics. If the brief has no data, plan a page that
  asks for it or use qualitative cards instead of a chart.
- Write all values in the same language the user used.`;

/** Reads a chat completion, tolerating extra prose around the JSON. */
async function callJson(system, user, { signal } = {}) {
  const url = `${config.aiBaseUrl.replace(/\/$/, '')}/chat/completions`;
  const res = await fetch(url, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      Authorization: `Bearer ${config.aiApiKey}`,
    },
    body: JSON.stringify({
      model: config.aiModel,
      messages: [
        { role: 'system', content: system },
        { role: 'user', content: user },
      ],
      temperature: 0.4,
      response_format: { type: 'json_object' },
    }),
    signal,
  });

  if (!res.ok) {
    const detail = await res.text().catch(() => '');
    const err = new Error(
      res.status === 401
        ? 'Invalid API key — check AI_API_KEY in .env'
        : `Model service returned ${res.status}${detail ? `: ${detail.slice(0, 200)}` : ''}`,
    );
    err.code = res.status === 401 ? 'LLM_AUTH' : 'LLM_UPSTREAM';
    throw err;
  }

  const json = await res.json();
  const content = json?.choices?.[0]?.message?.content;
  if (!content) throw new Error('The model returned no content');
  return extractJson(content);
}

export function extractJson(text) {
  const raw = String(text ?? '').trim();
  const fenced = raw.match(/```(?:json)?\s*([\s\S]*?)```/i);
  const candidate = fenced ? fenced[1] : raw;
  try {
    return JSON.parse(candidate);
  } catch {
    const start = candidate.indexOf('{');
    const end = candidate.lastIndexOf('}');
    if (start >= 0 && end > start) return JSON.parse(candidate.slice(start, end + 1));
    throw new Error('The model did not return valid JSON');
  }
}

const clamp = (s, max) => String(s ?? '').replace(/\s+/g, ' ').trim().slice(0, max);

/** Stage 1: the communication contract. */
export async function planStage1(brief) {
  if (!llmConfigured()) throw notConfigured();

  const text = clamp(brief, 4000);
  if (!text) throw new Error('A brief is required');

  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), config.aiTimeoutMs);
  try {
    const raw = await callJson(STAGE1_PROMPT, text, { signal: controller.signal });
    return normaliseStage1(raw);
  } catch (err) {
    if (err.name === 'AbortError') throw new Error(`Model response timed out after ${Math.round(config.aiTimeoutMs / 1000)}s`);
    throw err;
  } finally {
    clearTimeout(timer);
  }
}

/** Stage 2: three directions plus the page roster. */
export async function planStage2(brief, contract) {
  if (!llmConfigured()) throw notConfigured();

  // Validate before spending a model call: an empty brief wastes tokens and
  // returns an invented roster, which is worse than an error.
  const text = clamp(brief, 4000);
  if (!text) throw new Error('A brief is required');

  const payload = [
    `Brief:\n${text}`,
    '',
    'Agreed contract:',
    JSON.stringify(contract || {}, null, 2),
  ].join('\n');

  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), config.aiTimeoutMs);
  try {
    const raw = await callJson(STAGE2_PROMPT, payload, { signal: controller.signal });
    return normaliseStage2(raw, contract);
  } catch (err) {
    if (err.name === 'AbortError') throw new Error(`Model response timed out after ${Math.round(config.aiTimeoutMs / 1000)}s`);
    throw err;
  } finally {
    clearTimeout(timer);
  }
}

function notConfigured() {
  const err = new Error(
    'No model configured. Add AI_API_KEY to server/.env and restart the backend. Planning needs a model; templates and icons do not.',
  );
  err.code = 'LLM_NOT_CONFIGURED';
  return err;
}

const KINDS = new Set(['cover', 'section', 'bullets', 'paragraphs', 'quote', 'ending']);

function normaliseStage1(raw) {
  const pages = Number(raw?.suggested_pages);
  return {
    audience: clamp(raw?.audience, 300),
    objective: clamp(raw?.objective, 300),
    core_message: clamp(raw?.core_message, 300),
    delivery: ['live', 'read', 'presented-and-left-behind'].includes(raw?.delivery) ? raw.delivery : 'live',
    tone: clamp(raw?.tone, 80),
    suggested_pages: Number.isFinite(pages) ? Math.min(20, Math.max(4, Math.round(pages))) : 8,
    design_mode: raw?.design_mode === 'template' ? 'template' : 'free_design',
    reasoning: clamp(raw?.reasoning, 600),
  };
}

function normaliseStage2(raw, contract) {
  const directions = (Array.isArray(raw?.directions) ? raw.directions : [])
    .slice(0, 3)
    .map((d, i) => ({
      name: clamp(d?.name, 40) || `Direction ${i + 1}`,
      premise: clamp(d?.premise, 300),
      when_best: clamp(d?.when_best, 200),
    }));

  const rawRoster = Array.isArray(raw?.roster) ? raw.roster : [];
  const roster = [];

  for (const p of rawRoster) {
    const kind = String(p?.kind || '').toLowerCase();
    if (!KINDS.has(kind)) continue;

    const base = { kind, title: clamp(p?.title, 80), job: clamp(p?.job, 240) };

    if (kind === 'cover') {
      roster.push({ ...base, subtitle: clamp(p?.subtitle, 120) });
    } else if (kind === 'section') {
      const idx = Number(p?.index);
      roster.push({ ...base, index: Number.isFinite(idx) ? Math.min(99, Math.max(1, Math.round(idx))) : 1 });
    } else if (kind === 'bullets') {
      const bullets = (Array.isArray(p?.bullets) ? p.bullets : [])
        .map((b) => clamp(typeof b === 'string' ? b : b?.text, 120))
        .filter(Boolean)
        .slice(0, 6);
      if (!bullets.length) continue;
      roster.push({ ...base, bullets });
    } else if (kind === 'paragraphs') {
      const paragraphs = (Array.isArray(p?.paragraphs) ? p.paragraphs : [])
        .map((t) => clamp(t, 600))
        .filter(Boolean)
        .slice(0, 4);
      if (!paragraphs.length) continue;
      roster.push({ ...base, paragraphs });
    } else if (kind === 'quote') {
      const text = clamp(p?.text, 300);
      if (!text) continue;
      roster.push({ ...base, text });
    } else {
      roster.push(base);
    }
  }

  if (!roster.length) throw new Error('The model produced no usable pages. Try rephrasing the brief.');

  // Keep the roster well-formed regardless of what the model returned.
  if (roster[0].kind !== 'cover') {
    roster.unshift({ kind: 'cover', title: contract?.core_message?.slice(0, 60) || 'Untitled deck', job: 'Open the deck' });
  }
  if (roster[roster.length - 1].kind !== 'ending') {
    roster.push({ kind: 'ending', title: 'Thank you', job: 'Close the deck' });
  }

  const rec = Number(raw?.recommended);
  return {
    directions,
    recommended: Number.isFinite(rec) && rec >= 0 && rec < directions.length ? Math.round(rec) : 0,
    roster,
  };
}
