/**
 * Builds src/icons.json from lucide-static (ISC licensed, 1500+ offline icons).
 * Only a curated subset is shipped so the task pane stays fast to load.
 *
 * Usage: npm run icons
 */
import { readFileSync, writeFileSync, existsSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';

const here = dirname(fileURLToPath(import.meta.url));
const root = join(here, '..');
const nodesPath = join(root, 'node_modules/lucide-static/icon-nodes.json');

if (!existsSync(nodesPath)) {
  console.error('lucide-static not installed. Run: npm install');
  process.exit(1);
}

const nodes = JSON.parse(readFileSync(nodesPath, 'utf8'));

const CATEGORIES = [
  { id: 'business', label: '商务', icons: ['briefcase', 'building-2', 'target', 'flag', 'award', 'trophy', 'medal', 'star', 'heart', 'bookmark', 'calendar', 'clock', 'check', 'circle-check', 'x', 'circle-x', 'search', 'settings', 'sliders-horizontal', 'filter', 'list', 'list-ordered', 'layout-grid', 'layout-dashboard', 'layers', 'package', 'boxes', 'archive', 'inbox', 'mail', 'phone', 'message-square', 'users', 'user', 'user-plus', 'user-check', 'shield', 'shield-check', 'lock', 'key', 'eye', 'eye-off', 'scale', 'handshake', 'gavel'] },
  { id: 'chart', label: '数据', icons: ['chart-bar', 'chart-column', 'chart-line', 'chart-pie', 'chart-area', 'trending-up', 'trending-down', 'activity', 'gauge', 'percent', 'calculator', 'table', 'grid-3x3', 'database', 'server', 'cloud', 'cloud-upload', 'download', 'upload', 'file-text', 'file', 'folder', 'folder-open', 'save', 'printer', 'scanner', 'receipt', 'banknote', 'coins', 'piggy-bank', 'wallet', 'credit-card'] },
  { id: 'flow', label: '流程', icons: ['arrow-right', 'arrow-left', 'arrow-up', 'arrow-down', 'arrow-up-right', 'arrow-down-right', 'arrow-right-left', 'chevron-right', 'chevron-left', 'chevron-up', 'chevron-down', 'corner-down-right', 'git-branch', 'git-merge', 'workflow', 'refresh-cw', 'rotate-cw', 'repeat', 'shuffle', 'split', 'circle-dot', 'circle', 'square', 'triangle', 'diamond', 'magnet', 'link', 'unlink'] },
  { id: 'tech', label: '科技', icons: ['cpu', 'monitor', 'smartphone', 'laptop', 'tablet', 'keyboard', 'mouse', 'wifi', 'bluetooth', 'battery', 'plug', 'hard-drive', 'memory-stick', 'circuit-board', 'bot', 'brain', 'code', 'terminal', 'qr-code', 'fingerprint', 'scan', 'satellite', 'radar', 'atom', 'network'] },
  { id: 'people', label: '人物', icons: ['user-round', 'users-round', 'contact', 'id-card', 'smile', 'frown', 'hand', 'thumbs-up', 'thumbs-down', 'graduation-cap', 'presentation', 'mic', 'headphones', 'glasses', 'person-standing', 'accessibility'] },
  { id: 'doc', label: '文档', icons: ['book', 'book-open', 'notebook', 'pen-tool', 'pencil', 'highlighter', 'eraser', 'sticky-note', 'clipboard', 'clipboard-check', 'clipboard-list', 'file-check', 'file-plus', 'file-search', 'files', 'library', 'scroll', 'newspaper'] },
  { id: 'life', label: '生活', icons: ['house', 'map-pin', 'map', 'globe', 'plane', 'car', 'train-front', 'bike', 'coffee', 'utensils', 'shopping-cart', 'shopping-bag', 'gift', 'sun', 'moon', 'cloud-rain', 'leaf', 'flower-2', 'flame', 'droplet', 'zap', 'sprout', 'mountain', 'trees'] },
  { id: 'media', label: '媒体', icons: ['play', 'pause', 'video', 'camera', 'image', 'music', 'volume-2', 'film', 'podcast', 'radio', 'tv', 'clapperboard'] },
  { id: 'status', label: '状态', icons: ['calendar-days', 'calendar-check', 'alarm-clock', 'hourglass', 'timer', 'history', 'info', 'circle-alert', 'triangle-alert', 'circle-help', 'lightbulb', 'sparkles', 'rocket', 'compass', 'navigation', 'crosshair', 'loader', 'badge-check', 'timer-reset'] },
];

/** Chinese query aliases -> english icon names. Lets "打印" find "printer". */
const ALIASES = {
  '打印': ['printer'], '打印机': ['printer'], '扫描': ['scan', 'scanner'],
  '图表': ['chart-column', 'chart-bar', 'chart-line', 'chart-pie'], '柱状图': ['chart-column', 'chart-bar'],
  '折线图': ['chart-line'], '饼图': ['chart-pie'], '数据': ['database', 'table'],
  '增长': ['trending-up'], '下降': ['trending-down'], '趋势': ['trending-up', 'chart-line'],
  '团队': ['users', 'users-round'], '用户': ['user', 'user-round'], '客户': ['users', 'handshake'],
  '人物': ['user-round', 'person-standing'], '员工': ['id-card', 'users'],
  '目标': ['target', 'flag'], '战略': ['target', 'compass'], '计划': ['calendar-check', 'clipboard-list'],
  '时间': ['clock', 'calendar', 'hourglass'], '日程': ['calendar', 'calendar-days'],
  '流程': ['workflow', 'git-branch'], '步骤': ['list-ordered', 'git-branch'],
  '箭头': ['arrow-right'], '循环': ['refresh-cw', 'repeat'], '分支': ['git-branch', 'split'],
  '安全': ['shield', 'lock', 'shield-check'], '加密': ['lock', 'key'], '权限': ['key', 'shield'],
  '电脑': ['monitor', 'laptop'], '手机': ['smartphone'], '网络': ['wifi', 'network'],
  '云': ['cloud'], '服务器': ['server'], '芯片': ['cpu'], '人工智能': ['bot', 'brain'],
  '教育': ['graduation-cap', 'book-open'], '培训': ['presentation', 'graduation-cap'],
  '演讲': ['presentation', 'mic'], '会议': ['users', 'message-square'],
  '文件': ['file-text', 'file'], '文档': ['file-text', 'notebook'], '报告': ['file-text', 'clipboard-list'],
  '文件夹': ['folder'], '保存': ['save'], '下载': ['download'], '上传': ['upload'],
  '钱': ['banknote', 'coins'], '预算': ['calculator', 'wallet'], '成本': ['receipt', 'calculator'],
  '购物': ['shopping-cart', 'shopping-bag'], '礼物': ['gift'],
  '位置': ['map-pin'], '地图': ['map'], '全球': ['globe'], '飞机': ['plane'],
  '想法': ['lightbulb', 'sparkles'], '创新': ['sparkles', 'rocket'], '风险': ['triangle-alert'],
  '注意': ['triangle-alert', 'circle-alert'], '提示': ['info', 'lightbulb'],
  '成功': ['circle-check', 'badge-check'], '完成': ['circle-check', 'check'],
  '失败': ['circle-x', 'x'], '搜索': ['search'], '设置': ['settings', 'sliders-horizontal'],
  '筛选': ['filter'], '列表': ['list'], '布局': ['layout-grid', 'layout-dashboard'],
  '层': ['layers'], '产品': ['package', 'boxes'], '包裹': ['package'],
  '视频': ['video', 'film'], '图片': ['image'], '音乐': ['music'], '相机': ['camera'],
  '邮件': ['mail'], '电话': ['phone'], '消息': ['message-square'],
  '奖杯': ['trophy'], '奖牌': ['medal', 'award'], '星': ['star'], '心': ['heart'],
  '火箭': ['rocket'], '闪电': ['zap'], '火': ['flame'], '叶子': ['leaf'],
};

const icons = [];
const missing = [];

for (const cat of CATEGORIES) {
  for (const name of cat.icons) {
    const node = nodes[name];
    if (!node) { missing.push(name); continue; }
    const body = node.map(([tag, attrs]) => {
      const a = Object.entries(attrs).map(([k, v]) => `${k}="${v}"`).join(' ');
      return `<${tag} ${a}/>`;
    }).join('');
    icons.push({ name, category: cat.id, body });
  }
}

// Only keep aliases whose targets actually shipped.
const shipped = new Set(icons.map((i) => i.name));
const aliases = {};
for (const [k, list] of Object.entries(ALIASES)) {
  const kept = list.filter((n) => shipped.has(n));
  if (kept.length) aliases[k] = kept;
}

const out = {
  generatedAt: new Date().toISOString().slice(0, 10),
  license: 'Lucide icons, ISC License, https://lucide.dev',
  categories: CATEGORIES.map((c) => ({ id: c.id, label: c.label })),
  aliases,
  icons,
};

writeFileSync(join(root, 'src/icons.json'), JSON.stringify(out), 'utf8');

const byCat = Object.fromEntries(CATEGORIES.map((c) => [c.id, icons.filter((i) => i.category === c.id).length]));
console.log(`icons written: ${icons.length}`);
console.log('per category:', byCat);
if (missing.length) console.log('skipped (not in lucide):', missing.join(', '));
