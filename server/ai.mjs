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

export const PAGE_KINDS = [
  'cover',
  'section',
  'bullets',
  'paragraphs',
  'quote',
  'ending',
  // The visual kinds. A deck made only of bullet pages is the thing users
  // describe as "no design", so the model is pushed towards these.
  'stats',
  'cards',
  'chart',
  'table',
  'compare',
  'timeline',
];

const SYSTEM_PROMPT = `You are a senior presentation designer. Turn the user's request into a slide page specification.

Output JSON only — no explanation, no markdown code fences. Shape:
{
  "title": "Deck title",
  "pages": [ ...page objects... ]
}

A page object must be exactly one of these:

TEXT PAGES
{"kind":"cover","title":"Main title","subtitle":"Subtitle"}
{"kind":"ending","title":"Thank you","subtitle":"Questions welcome"}
{"kind":"section","title":"Section name","index":1,"subtitle":"Optional one-line scope"}
{"kind":"bullets","title":"Slide title","bullets":[{"text":"point","level":1}]}
{"kind":"paragraphs","title":"Slide title","paragraphs":["A full sentence."]}
{"kind":"quote","title":"Attribution","text":"A key takeaway"}

VISUAL PAGES — prefer these over bullets wherever the content allows
{"kind":"stats","title":"Slide title","stats":[{"value":"1.2亿","label":"Annual revenue","note":"optional"}],"takeaway":"one sentence"}
  Use for 2-4 headline numbers. value is short (<= 8 characters), label <= 24 chars.
{"kind":"cards","title":"Slide title","cards":[{"title":"Card title","body":"One sentence."}]}
  Use for 2-6 parallel ideas. This is the default replacement for a bullet list.
{"kind":"chart","title":"Slide title","chartType":"column","data":{"labels":["Q1","Q2"],"series":[{"name":"Revenue","values":[22,26]}]},"takeaway":"one sentence"}
  chartType is "column" or "bar" only. 3-8 labels. 1-2 series. Values are numbers.
{"kind":"table","title":"Slide title","columns":["Quarter","Revenue","YoY"],"rows":[["Q1","22","+12%"]],"note":"optional source line"}
  2-5 columns, 2-6 rows, 4 columns max. Cells are short strings.
{"kind":"compare","title":"Slide title","left":{"title":"Option A","points":["..."]},"right":{"title":"Option B","points":["..."]}}
  Use for trade-offs, before/after, pros/cons. 2-5 points per side.
{"kind":"timeline","title":"Slide title","steps":[{"title":"Q1 Foundations","body":"One sentence."}]}
  Use for roadmaps and phased plans. 3-5 steps, in order.

Hard rules:
1. The first page is a cover and the last is an ending. Both are required.
2. Vary the page kinds. A deck of nothing but "bullets" is a failed deck: use
   stats for headline numbers, cards for parallel ideas, chart when you have
   data, table for detail, compare for trade-offs, timeline for plans.
3. At most 6 bullets per page, level 1 or 2 only, and a level-2 bullet must
   directly follow a level-1 bullet. Prefer cards over bullets past 3 points.
4. Keep each bullet under 20 words. Long prose goes in a paragraphs page.
5. Keep slide titles under 12 words. Do not end a title with a period.
6. Aim for 6 to 14 pages with balanced information density.
7. Be specific and substantive. Never emit placeholder text like "Point one".
8. Chart and table values must be plausible numbers consistent with the request.
   Never invent precise statistics the user did not provide; if you must
   illustrate, use clearly generic labels.
9. Write all content in the same language the user writes in. If the user writes
   in Chinese, write Chinese content.`;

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
      pages.push({ kind, title: clampText(p.title, 30) || 'Thank you', subtitle: clampText(p.subtitle, 60) });
      continue;
    }

    if (kind === 'stats') {
      const stats = (Array.isArray(p.stats) ? p.stats : [])
        .map((x) => ({
          value: clampText(x?.value, 12),
          label: clampText(x?.label, 40),
          note: clampText(x?.note, 40),
        }))
        // A number without a label is unreadable, and a label without a number
        // is not a stat; both have to be present.
        .filter((x) => x.value && x.label)
        .slice(0, 4);
      if (stats.length < 2) continue;
      pages.push({ kind, title: clampText(p.title, 40), stats, takeaway: clampText(p.takeaway, 160) });
      continue;
    }

    if (kind === 'cards') {
      const cards = (Array.isArray(p.cards) ? p.cards : [])
        .map((x) => ({ title: clampText(x?.title, 40), body: clampText(x?.body, 160) }))
        .filter((x) => x.title)
        .slice(0, 6);
      if (cards.length < 2) continue;
      pages.push({ kind, title: clampText(p.title, 40), cards });
      continue;
    }

    if (kind === 'chart') {
      const labels = (Array.isArray(p.data?.labels) ? p.data.labels : [])
        .map((l) => clampText(l, 24))
        .filter(Boolean)
        .slice(0, 8);
      const series = (Array.isArray(p.data?.series) ? p.data.series : [])
        .map((x) => ({
          name: clampText(x?.name, 40),
          // Chart labels without a matching value are dropped, not zero-filled:
          // a silent zero reads as real data.
          values: (Array.isArray(x?.values) ? x.values : [])
            .map((v) => (Number.isFinite(Number(v)) ? Number(v) : null))
            .slice(0, labels.length),
        }))
        .filter((x) => x.values.some((v) => v !== null))
        .slice(0, 2);

      const clean = series.map((x) => ({ name: x.name, values: x.values.map((v) => v ?? 0) }));
      if (labels.length < 2 || !clean.length) continue;
      if (new Set(labels).size !== labels.length) continue;

      pages.push({
        kind,
        title: clampText(p.title, 40),
        // Only the two orientations every renderer can draw faithfully survive.
        chartType: String(p.chartType || '').toLowerCase() === 'bar' ? 'bar' : 'column',
        data: { labels, series: clean },
        takeaway: clampText(p.takeaway, 160),
      });
      continue;
    }

    if (kind === 'table') {
      const columns = (Array.isArray(p.columns) ? p.columns : []).map((c) => clampText(c, 30)).filter(Boolean).slice(0, 5);
      const rows = (Array.isArray(p.rows) ? p.rows : [])
        .filter(Array.isArray)
        .map((r) => r.map((c) => clampText(c, 60)).slice(0, columns.length))
        .filter((r) => r.length === columns.length)
        .slice(0, 6);
      if (columns.length < 2 || !rows.length) continue;
      pages.push({ kind, title: clampText(p.title, 40), columns, rows, note: clampText(p.note, 120) });
      continue;
    }

    if (kind === 'compare') {
      const side = (x) => ({
        title: clampText(x?.title, 30),
        points: (Array.isArray(x?.points) ? x.points : []).map((t) => clampText(t, 100)).filter(Boolean).slice(0, 5),
      });
      const left = side(p.left);
      const right = side(p.right);
      if (!left.points.length || !right.points.length) continue;
      pages.push({ kind, title: clampText(p.title, 40), left, right });
      continue;
    }

    if (kind === 'timeline') {
      const steps = (Array.isArray(p.steps) ? p.steps : [])
        .map((x) => ({ title: clampText(x?.title, 40), body: clampText(x?.body, 120) }))
        .filter((x) => x.title)
        .slice(0, 5);
      if (steps.length < 2) continue;
      pages.push({ kind, title: clampText(p.title, 40), steps });
      continue;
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
