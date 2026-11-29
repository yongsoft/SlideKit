/**
 * LLM adapter that turns a conversation into SlideKit page specs.
 *
 * The model is asked for a compact JSON spec rather than SVG on purpose:
 *   - a spec is small, so it streams fast and costs little
 *   - it is validated before use, so a bad generation cannot corrupt the deck
 *   - the same spec renders two ways (native Office.js shapes, or SVG ->
 *     ppt-master), so AI quality and export fidelity stay decoupled
 */
import { config, llmConfigured } from './config.mjs';

export const PAGE_KINDS = ['cover', 'section', 'bullets', 'paragraphs', 'quote', 'ending'];

const SYSTEM_PROMPT = `You are a senior presentation designer. Turn the user's request into a slide page specification.

Output JSON only — no explanation, no markdown code fences. Shape:
{
  "title": "Deck title",
  "pages": [ ...page objects... ]
}

A page object must be exactly one of these:
{"kind":"cover","title":"Main title","subtitle":"Subtitle"}
{"kind":"section","title":"Section name","index":1}
{"kind":"bullets","title":"Slide title","bullets":[{"text":"point","level":1}]}
{"kind":"paragraphs","title":"Slide title","paragraphs":["A full sentence."]}
{"kind":"quote","title":"Attribution","text":"A key takeaway"}
{"kind":"ending","title":"Thank you"}

Hard rules:
1. The first page must be a cover, the last must be an ending.
2. At most 6 bullets per page. level is 1 or 2 only. A level-2 bullet must directly follow a level-1 bullet.
3. Keep each bullet under 20 words. Long prose belongs in a paragraphs page, not a bullet.
4. Keep slide titles under 12 words.
5. Aim for 5 to 15 pages with balanced information density.
6. Be specific and substantive. Never emit placeholder text like "Point one" or "Content two".
7. Write all content in the same language the user writes in. If the user writes in Chinese, write Chinese content.`;

function userContent(messages) {
  return messages
    .map((m) => `${m.role === 'user' ? 'User' : 'Assistant'}: ${m.content}`)
    .join('\n');
}

/** Calls an OpenAI-compatible chat endpoint. */
async function chat(messages, { signal } = {}) {
  const url = `${config.aiBaseUrl.replace(/\/$/, '')}/chat/completions`;
  const body = {
    model: config.aiModel,
    messages,
    temperature: 0.6,
    response_format: { type: 'json_object' },
  };

  const res = await fetch(url, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      Authorization: `Bearer ${config.aiApiKey}`,
    },
    body: JSON.stringify(body),
    signal,
  });

  if (!res.ok) {
    const detail = await res.text().catch(() => '');
    const hint =
      res.status === 401
        ? 'Invalid API key — check AI_API_KEY in .env'
        : res.status === 404
          ? 'Endpoint or model not found — check AI_BASE_URL / AI_MODEL'
          : res.status === 402
            ? 'Insufficient account balance'
            : `Model service returned ${res.status}`;
    const err = new Error(`${hint}${detail ? `：${detail.slice(0, 300)}` : ''}`);
    err.code = res.status === 401 ? 'LLM_AUTH' : res.status === 404 ? 'LLM_ENDPOINT' : 'LLM_UPSTREAM';
    throw err;
  }

  const json = await res.json();
  const content = json?.choices?.[0]?.message?.content;
  if (!content) throw new Error('The model returned no content');
  return content;
}

/** Extracts a JSON object even if the model wrapped it in prose or fences. */
export function extractJson(text) {
  const raw = String(text ?? '').trim();
  const fenced = raw.match(/```(?:json)?\s*([\s\S]*?)```/i);
  const candidate = fenced ? fenced[1] : raw;

  try {
    return JSON.parse(candidate);
  } catch {
    const start = candidate.indexOf('{');
    const end = candidate.lastIndexOf('}');
    if (start >= 0 && end > start) {
      return JSON.parse(candidate.slice(start, end + 1));
    }
    throw new Error('The model did not return valid JSON');
  }
}

const clampText = (s, max = 400) => String(s ?? '').replace(/\s+/g, ' ').trim().slice(0, max);

/**
 * Defensive validation: the model is untrusted input. Anything unrecognised is
 * dropped rather than rendered, so a bad response degrades instead of breaking.
 */
export function validateSpec(raw) {
  if (!raw || typeof raw !== 'object') throw new Error('Spec is empty');

  const title = clampText(raw.title, 80) || 'Untitled deck';
  const inputPages = Array.isArray(raw.pages) ? raw.pages : [];
  const pages = [];

  for (const p of inputPages) {
    if (!p || typeof p !== 'object') continue;
    const kind = String(p.kind || '').toLowerCase();
    if (!PAGE_KINDS.includes(kind)) continue;

    if (kind === 'cover') {
      pages.push({ kind, title: clampText(p.title, 60) || title, subtitle: clampText(p.subtitle, 80) });
      continue;
    }

    if (kind === 'section') {
      pages.push({
        kind,
        title: clampText(p.title, 40) || 'Section',
        index: Number.isFinite(Number(p.index)) ? Math.max(1, Math.min(99, Math.round(Number(p.index)))) : pages.length + 1,
      });
      continue;
    }

    if (kind === 'bullets') {
      const rawBullets = Array.isArray(p.bullets) ? p.bullets : [];
      const bullets = [];
      for (const b of rawBullets.slice(0, 6)) {
        const text = clampText(typeof b === 'string' ? b : b?.text, 120);
        if (!text) continue;
        let level = Number(b?.level) === 2 ? 2 : 1;
        // A level-2 bullet with nothing above it would render without context.
        if (level === 2 && bullets.length === 0) level = 1;
        bullets.push({ text, level });
      }
      if (bullets.length === 0) continue;
      pages.push({ kind, title: clampText(p.title, 40), bullets });
      continue;
    }

    if (kind === 'paragraphs') {
      const paras = (Array.isArray(p.paragraphs) ? p.paragraphs : [])
        .map((t) => clampText(t, 600))
        .filter(Boolean)
        .slice(0, 4);
      if (!paras.length) continue;
      pages.push({ kind, title: clampText(p.title, 40), paragraphs: paras });
      continue;
    }

    if (kind === 'quote') {
      const text = clampText(p.text, 300);
      if (!text) continue;
      pages.push({ kind, title: clampText(p.title, 40), text });
      continue;
    }

    if (kind === 'ending') {
      pages.push({ kind, title: clampText(p.title, 30) || 'Thank you' });
    }
  }

  if (pages.length === 0) {
    throw new Error('The model produced no usable pages. Try rephrasing your request.');
  }

  // Guarantee the deck opens and closes properly.
  if (pages[0].kind !== 'cover') {
    pages.unshift({ kind: 'cover', title, subtitle: '' });
  }
  if (pages[pages.length - 1].kind !== 'ending') {
    pages.push({ kind: 'ending', title: 'Thank you' });
  }

  return { title, pages };
}

/**
 * @param {Array<{role:'user'|'assistant', content:string}>} messages
 * @returns {Promise<{title:string, pages:object[]}>}
 */
export async function generateSpec(messages) {
  if (!llmConfigured()) {
    const err = new Error(
      'No model configured. Add AI_API_KEY (and optionally AI_BASE_URL, AI_MODEL) to server/.env, then restart the backend. The Outline tab works without a model.',
    );
    err.code = 'LLM_NOT_CONFIGURED';
    throw err;
  }

  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), config.aiTimeoutMs);

  try {
    const content = await chat(
      [
        { role: 'system', content: SYSTEM_PROMPT },
        { role: 'user', content: userContent(messages) },
      ],
      { signal: controller.signal },
    );
    return validateSpec(extractJson(content));
  } catch (err) {
    if (err.name === 'AbortError') {
      throw new Error(`Model response timed out after ${Math.round(config.aiTimeoutMs / 1000)}s`);
    }
    throw err;
  } finally {
    clearTimeout(timer);
  }
}
