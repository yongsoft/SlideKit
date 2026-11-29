/**
 * A stand-in OpenAI-compatible endpoint, used by the E2E test.
 *
 * Purpose: exercise the real backend path (fetch -> validate -> compile)
 * without needing a paid API key. It returns a fixed spec whose content is
 * deliberately messy — a missing cover, an unknown page kind, a leading
 * level-2 bullet, and too many bullets — so the validation layer is tested too.
 *
 * Usage: node scripts/mock-llm.mjs [port]
 */
import http from 'node:http';

const PORT = Number(process.argv[2]) || 3999;

export const MOCK_SPEC = {
  title: '2026 年度工作总结',
  pages: [
    // no cover on purpose: the server must inject one
    { kind: 'bullets', title: '业绩回顾', bullets: [
      { text: '营收同比增长 30%', level: 2 },          // leading level-2 -> promoted
      { text: '客户数从 120 增至 240', level: 1 },
      { text: '订阅客户占 60%', level: 2 },
      { text: 'NPS 由 52 提升至 68', level: 1 },
      { text: '第七条第1', level: 1 },                  // exceeds the 6-bullet cap
      { text: '第七条第2', level: 1 },
      { text: '第七条第3', level: 1 },
    ] },
    { kind: 'smartart', title: '不支持的类型' },          // must be dropped
    { kind: 'quote', title: '彼得·德鲁克', text: '效率是把事情做对，效能是做对的事情。' },
    { kind: 'ending', title: '谢谢' },
  ],
};

const server = http.createServer((req, res) => {
  if (req.method !== 'POST' || !req.url.includes('/chat/completions')) {
    res.writeHead(404).end('not found');
    return;
  }

  let body = '';
  req.on('data', (c) => (body += c));
  req.on('end', () => {
    const payload = {
      id: 'mock-1',
      object: 'chat.completion',
      model: 'mock',
      choices: [
        {
          index: 0,
          message: { role: 'assistant', content: JSON.stringify(MOCK_SPEC) },
          finish_reason: 'stop',
        },
      ],
    };
    const out = JSON.stringify(payload);
    res.writeHead(200, { 'Content-Type': 'application/json' });
    res.end(out);
  });
});

server.listen(PORT, '127.0.0.1', () => {
  console.log(`mock LLM listening on http://127.0.0.1:${PORT}/v1`);
});
