// 读写 Word：把一件 .docx 打成带编号的清单，再把写好的改动原地施加回去。没指到的段落一个字节不动。
// 做法来自桌面应用的 to-docx（Python），这里改写成 Node，律师不用另装 Python。
import { deflateRawSync, inflateRawSync } from 'node:zlib';

// ---- zip ----

const TABLE = Array.from({ length: 256 }, (_, n) => {
  for (let k = 0; k < 8; k++) n = n & 1 ? 0xedb88320 ^ (n >>> 1) : n >>> 1;
  return n >>> 0;
});
// Node 18 的 zlib 还没有 crc32
export const crc32 = (buf) => {
  let c = 0xffffffff;
  for (const b of buf) c = TABLE[(c ^ b) & 255] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
};

export function unzip(buf) {
  let end = buf.length - 22;
  while (end >= 0 && buf.readUInt32LE(end) !== 0x06054b50) end--;
  if (end < 0) throw new Error('不是有效的 Office 文件（可能是旧的 .doc/.xls，或加了密码）');
  const files = new Map();
  let at = buf.readUInt32LE(end + 16);
  for (let n = buf.readUInt16LE(end + 10); n > 0; n--) {
    const [method, size] = [buf.readUInt16LE(at + 10), buf.readUInt32LE(at + 20)];
    const [name, extra, note] = [28, 30, 32].map((x) => buf.readUInt16LE(at + x));
    const local = buf.readUInt32LE(at + 42);
    const start = local + 30 + buf.readUInt16LE(local + 26) + buf.readUInt16LE(local + 28);
    const raw = buf.subarray(start, start + size);
    const path = buf.toString('utf8', at + 46, at + 46 + name);
    if (!path.endsWith('/')) files.set(path, method ? inflateRawSync(raw, { maxOutputLength: 1 << 28 }) : raw);
    at += 46 + name + extra + note;
  }
  return files;
}

export function zip(files) {
  const parts = [];
  const index = [];
  let at = 0;
  for (const [path, data] of files) {
    const name = Buffer.from(path);
    const body = deflateRawSync(data);
    const head = Buffer.alloc(26);
    head.writeUInt16LE(20, 0);
    head.writeUInt16LE(0x0800, 2); // 文件名是 UTF-8
    head.writeUInt16LE(8, 4);
    head.writeUInt16LE(0x21, 8); // 固定日期 1980-01-01
    head.writeUInt32LE(crc32(data), 10);
    head.writeUInt32LE(body.length, 14);
    head.writeUInt32LE(data.length, 18);
    head.writeUInt16LE(name.length, 22);
    const tail = Buffer.alloc(14);
    tail.writeUInt32LE(at, 10);
    parts.push(Buffer.from('PK\x03\x04'), head, name, body);
    index.push(Buffer.from('PK\x01\x02\x14\x00'), head, tail, name);
    at += 30 + name.length + body.length;
  }
  const central = Buffer.concat(index);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(files.size, 8);
  end.writeUInt16LE(files.size, 10);
  end.writeUInt32LE(central.length, 12);
  end.writeUInt32LE(at, 16);
  return Buffer.concat([...parts, central, end]);
}

// ---- XML：只求原样读进来、原样写回去 ----

const TOKEN = /<(?:!--[^]*?--|\?[^]*?\?|!\[CDATA\[[^]*?\]\]|\/[^>]+|([^\s/>!?]+)((?:\s+[^\s=]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?))>|[^<]+/g;

export function parseXml(xml) {
  const root = { tag: '', kids: [] };
  let node = root;
  for (const m of xml.matchAll(TOKEN)) {
    if (m[1]) {
      const child = { tag: m[1], attrs: m[2], kids: [], up: node };
      node.kids.push(child);
      if (!m[3]) node = child;
    } else if (m[0].startsWith('</')) node = node.up ?? root;
    else node.kids.push({ raw: m[0], up: node });
  }
  if (node !== root) throw new Error('文件内容不完整，读不出来');
  return root;
}
const write = (n) => {
  if (n.raw !== undefined) return n.raw;
  const inner = n.kids.map(write).join('');
  if (!n.tag) return inner;
  return inner ? `<${n.tag}${n.attrs}>${inner}</${n.tag}>` : `<${n.tag}${n.attrs}/>`;
};

const ENTITY = { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" };
const decode = (s) => s.replace(/&(?:#(\d+)|#x([\da-f]+)|(\w+));/gi, (all, dec, hex, name) =>
  name ? ENTITY[name] ?? all : String.fromCodePoint(dec ? Number(dec) : parseInt(hex, 16)));
const encode = (s) => s.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').replace(/[&<>"]/g, (c) => `&${{ '&': 'amp', '<': 'lt', '>': 'gt', '"': 'quot' }[c]};`);

export const attr = (n, name) => {
  const m = new RegExp(`\\s${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(n?.attrs ?? '');
  return m ? decode(m[1] ?? m[2]) : undefined;
};
export const kid = (n, tag) => n?.kids.find((k) => k.tag === tag);
export const kids = (n, tag) => n.kids.filter((k) => k.tag === tag);
export function all(n, tag, out = []) {
  for (const k of n.kids ?? []) {
    if (k.tag === tag) out.push(k);
    if (k.kids) all(k, tag, out);
  }
  return out;
}
export const rawText = (n) => (n.raw !== undefined ? decode(n.raw.replace(/^<!\[CDATA\[|\]\]>$/g, '')) : n.kids.map(rawText).join(''));
const el = (tag, attrs = '', ...children) => {
  const n = { tag, attrs, kids: children };
  children.forEach((k) => { k.up = n; });
  return n;
};
const clone = (n, up) => {
  if (n.raw !== undefined) return { raw: n.raw, up };
  const c = { tag: n.tag, attrs: n.attrs, up };
  c.kids = n.kids.map((k) => clone(k, c));
  return c;
};
const drop = (n) => { n.up.kids.splice(n.up.kids.indexOf(n), 1); };
const put = (n, anchor, offset) => {
  n.up = anchor.up;
  anchor.up.kids.splice(anchor.up.kids.indexOf(anchor) + offset, 0, n);
};
const ancestor = (n, tag) => {
  for (n = n.up; n; n = n.up) if (n.tag === tag) return n;
  return null;
};

// ---- 段落和字 ----

const runText = (r) => r.kids.map((k) => {
  if (k.tag === 'w:t') return rawText(k);
  if (k.tag === 'w:tab' || k.tag === 'w:ptab') return '\t';
  if (k.tag === 'w:cr' || (k.tag === 'w:br' && [undefined, 'textWrapping'].includes(attr(k, 'w:type')))) return '\n';
  return k.tag === 'w:noBreakHyphen' ? '-' : '';
}).join('');
function setText(r, text) {
  r.kids = r.kids.filter((k) => k.tag === 'w:rPr');
  for (const part of text.split(/([\t\n])/)) {
    if (!part) continue;
    const k = part === '\t' ? el('w:tab') : part === '\n' ? el('w:br') : el('w:t', ' xml:space="preserve"', { raw: encode(part) });
    k.up = r;
    r.kids.push(k);
  }
}
// 只算这一段自己的字；文本框里的是另外几段。
const runsIn = (n) => n.kids?.flatMap((k) => (k.tag === 'w:p' ? [] : k.tag === 'w:r' ? [k, ...runsIn(k)] : runsIn(k))) ?? [];
const textOf = (p) => runsIn(p).map(runText).join('');
function runs(p) {
  let at = 0;
  return runsIn(p).map((r) => {
    const s = at;
    at += runText(r).length;
    return { r, s, e: at };
  });
}

const yellowShade = (n) => (attr(n, 'w:fill') ?? '').toUpperCase() === 'FFFF00';
function isYellow(r) {
  const pr = kid(r, 'w:rPr');
  const h = kid(pr ?? el(''), 'w:highlight');
  return (h && attr(h, 'w:val') !== 'none') || (pr && kids(pr, 'w:shd').some(yellowShade)) || false;
}
// rPr 里各项有固定次序，乱了 Word 会报修复；这些都排在 highlight 后面。
const AFTER = ['u', 'effect', 'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath', 'rPrChange'].map((t) => `w:${t}`);
const bleach = (pr) => { pr.kids = pr.kids.filter((k) => k.tag !== 'w:highlight' && !(k.tag === 'w:shd' && yellowShade(k))); };
function setYellow(r, on) {
  let pr = kid(r, 'w:rPr');
  if (!pr) {
    if (!on) return;
    pr = el('w:rPr');
    pr.up = r;
    r.kids.unshift(pr);
  }
  bleach(pr);
  if (!on) return;
  const h = el('w:highlight', ' w:val="yellow"');
  h.up = pr;
  const at = pr.kids.findIndex((k) => AFTER.includes(k.tag));
  pr.kids.splice(at < 0 ? pr.kids.length : at, 0, h);
}
// 这一段里连着的、符合 test 的字，从哪到哪。
function ranges(p, test) {
  const out = [];
  for (const { r, s, e } of runs(p)) {
    if (e === s || !test(r)) continue;
    if (out.at(-1)?.[1] === s) out.at(-1)[1] = e;
    else out.push([s, e]);
  }
  return out;
}
const yellowRanges = (p) => ranges(p, isYellow);

// 占位的形状，先匹配到的赢，所以长的在前。
const SLOT = /X+年X+月X*日?|（20X{1,2}）|20XX|【[^】\n]*】|X{2,}|×{2,}|＿{2,}|_{3,}|(?<![A-Za-z])X(?=[家元名人份次个件笔项户万亿])/g;
// 没写的年月日。年份写了一半的、只空着「日」的也算；「出生 年 月 日」是栏目名，不算。
const GAP = '[ \\t\\u00a0\\u2002\\u2003\\u3000]';
const DATE = new RegExp(`(?<year>(?<!\\d)(?:20|19)\\d{0,2}|二[〇○零][〇○零一二三四五六七八九]{0,2})?(?<gap>${GAP}*)年(?:${GAP}+|${GAP}*\\d{1,2})月${GAP}+日`, 'g');
const underlined = (r) => !['none', undefined].includes(attr(kid(kid(r, 'w:rPr') ?? el(''), 'w:u'), 'w:val'));
function blanks(p, text) {
  const lines = ranges(p, underlined);
  const dates = [...text.matchAll(DATE)].flatMap(({ index, 0: all, groups: { year, gap } }) => {
    const [s, e, to] = [index, index + all.length, index + (year ?? '').length + gap.length];
    if (year) return [[s, e]];
    if (/生\s*$/.test(text.slice(0, to)) || (!gap && to)) return [];
    // 「年」前面画着线的，连线一起；没画线的，只算贴着「年」的几个，前面多半是排版用的，或是另一处空
    const line = lines.findLast(([from]) => from < to);
    return [[line?.[1] >= to ? Math.max(s, line[0]) : Math.max(s, to - 4, line?.[1] ?? 0), e]];
  });
  // 带下划线的空白：整段线都空着，或和字画在同一条线上、空得够长
  const empty = lines.flatMap(([from, to]) => {
    const part = text.slice(from, to);
    return /^(\s{2,}|\t)$/.test(part) ? [[from, to]] : [...part.matchAll(/\s{4,}/g)].map((m) => [from + m.index, from + m.index + m[0].length]);
  });
  return [...dates, ...empty.filter(([s, e]) => !dates.some(([a, b]) => a < e && s < b))];
}
// blank 是没写字的空白。页眉页脚里的空白和一串下划线是分隔线，不是占位。
function slots(p) {
  const text = textOf(p);
  const marked = [...text.matchAll(SLOT)].map((m) => ({ s: m.index, e: m.index + m[0].length, text: m[0] }));
  if (marginOf(p)) return marked.filter((x) => !/^[_＿]/.test(x.text));
  return [...marked, ...blanks(p, text).map(([s, e]) => ({ s, e, text: text.slice(s, e), blank: true }))].sort((x, y) => x.s - y.s);
}
const covered = (ranges, s, e) => ranges.some(([a, b]) => a <= s && e <= b);

// ---- 表格 ----

const span = (tc) => Number(attr(kid(kid(tc, 'w:tcPr') ?? el(''), 'w:gridSpan'), 'w:val') ?? 1);
const merged = (tc) => {
  const m = kid(kid(tc, 'w:tcPr') ?? el(''), 'w:vMerge');
  return m && [undefined, 'continue'].includes(attr(m, 'w:val'));
};
function place(p, tables) {
  const tc = ancestor(p, 'w:tc');
  if (!tc || marginOf(p)) return null;
  const tr = ancestor(tc, 'w:tr');
  const cells = kids(tr, 'w:tc');
  const n = cells.indexOf(tc);
  const before = Number(attr(kid(kid(tr, 'w:trPr') ?? el(''), 'w:gridBefore'), 'w:val') ?? 0);
  const first = cells.slice(0, n).reduce((sum, c) => sum + span(c), before) + 1;
  const tbl = ancestor(tr, 'w:tbl');
  const label = `表${tables.indexOf(tbl) + 1} 行${kids(tbl, 'w:tr').indexOf(tr) + 1} 格${n + 1}`;
  const wide = span(tc);
  return { tc, label, column: wide > 1 ? `[跨第${first}-${first + wide - 1}列] ` : first !== n + 1 ? `[在第${first}列] ` : '' };
}

// 空着的格子，认它的第一段。并在上一行的、放着图的不算。
function hollow(p) {
  const tc = ancestor(p, 'w:tc');
  return !!tc && !merged(tc) && all(tc, 'w:p')[0] === p && !['w:drawing', 'w:pict'].some((t) => all(tc, t).length) && !all(tc, 'w:p').some(textOf);
}

// ---- 打开、列清单、存 ----

export function openDocx(buf) {
  const files = unzip(buf);
  const part = files.get('word/document.xml');
  if (!part) throw new Error('这不是 Word 文件');
  const root = parseXml(part.toString('utf8').replace(/^\uFEFF/, ''));
  const body = all(root, 'w:body')[0];
  if (!body) throw new Error('读不出这件 Word 的正文');
  return { files, root, body, margins: marginsOf(files, root) };
}
const on = (n) => !!n && !['0', 'false', 'off'].includes(attr(n, 'w:val'));
const xmlOf = (files, path) => parseXml((files.get(path)?.toString('utf8') ?? '').replace(/^\uFEFF/, ''));
// 打印得出来的页眉页脚：首页、偶数页的要启用了才算，免得把看不见的字标黄。
function marginsOf(files, root) {
  const targets = new Map(all(xmlOf(files, 'word/_rels/document.xml.rels'), 'Relationship').map((r) => [attr(r, 'Id'), attr(r, 'Target').replace(/^\/?(word\/)?/, 'word/')]));
  const even = on(all(xmlOf(files, 'word/settings.xml'), 'w:evenAndOddHeaders')[0]);
  const refs = new Map(); // 这一节没写的，沿用上一节的
  const found = new Map();
  for (const sect of all(root, 'w:sectPr').filter((x) => !ancestor(x, 'w:sectPrChange'))) {
    for (const [tag, name] of [['w:headerReference', '页眉'], ['w:footerReference', '页脚']]) {
      for (const k of kids(sect, tag)) refs.set(`${name}${attr(k, 'w:type')}`, targets.get(attr(k, 'r:id')));
      for (const type of ['default', on(kid(sect, 'w:titlePg')) && 'first', even && 'even']) {
        const path = refs.get(`${name}${type}`);
        if (files.has(path) && !found.has(path)) found.set(path, { path, name, root: xmlOf(files, path) });
      }
    }
  }
  return [...found.values()].sort((a, b) => (a.name === b.name ? 0 : a.name === '页眉' ? -1 : 1));
}
// 文本框在文件里存两份，备用的那份（Fallback）不列
const inside = (n) => all(n, 'w:p').filter((p) => !ancestor(p, 'mc:Fallback'));
// 页眉页脚里空的和只有页码的不列。
const PAGE_NO = /[第页共\s\p{P}\p{S}\d]/gu;
const marginLines = (doc) => doc.margins.flatMap(({ name, root }) => inside(root).filter((p) => textOf(p).replace(PAGE_NO, '')).map((p) => ({ p, name })));
// 正文在前，页眉页脚接在后面。
const paragraphs = (doc) => [...inside(doc.body), ...marginLines(doc).map(({ p }) => p)];
const marginOf = (p) => (ancestor(p, 'w:hdr') ? '页眉' : ancestor(p, 'w:ftr') ? '页脚' : '');
export const plainText = (doc) => inside(doc.body).map(textOf).join('\n');

function mark(text, holes, yellow) {
  const at = new Map();
  const add = (i, s, front) => at.set(i, front ? s + (at.get(i) ?? '') : (at.get(i) ?? '') + s);
  yellow.forEach(([s]) => add(s, '⟪'));
  holes.forEach(({ s }, i) => add(s, `⟦${i + 1} `));
  // 同一位置先收后开；槽在高亮里面，所以先收槽
  yellow.forEach(([, e]) => add(e, '⟫', true));
  holes.forEach(({ e }) => add(e, '⟧', true));
  let out = '';
  for (let i = 0; i <= text.length; i++) out += (at.get(i) ?? '') + (text[i] ?? '');
  return out;
}
export function listing(doc) {
  const tables = all(doc.body, 'w:tbl');
  return paragraphs(doc).map((p, i) => {
    const text = textOf(p);
    const where = place(p, tables);
    const tag = /^\s*（?注[：:]/.test(text) ? '[说明] ' : !text && where && merged(where.tc) ? '[并在上一行] ' : '';
    return `p${i} ${marginOf(p) && `[${marginOf(p)}] `}${where ? `[${where.label}] ${where.column}` : ''}${tag}${mark(text, slots(p), yellowRanges(p)).replaceAll('\n', '⏎')}`; // 一段一行
  }).join('\n');
}
// 有几处要填的空，连同空着的格子。
export const countBlanks = (doc) => countSlots(doc) + paragraphs(doc).filter((p) => !marginOf(p) && hollow(p)).length;
// 不算空格子：办过的文书里，表格也常有空着的备注栏。
export const countSlots = (doc) => paragraphs(doc).reduce((sum, p) => sum + slots(p).length, 0);
// 一段一行，黄色处用 ⟪⟫ 标出。页眉页脚的注明。
export const rows = (doc) => paragraphs(doc).map((p) => `${marginOf(p) && `${marginOf(p)}：`}${mark(textOf(p), [], yellowRanges(p)).replaceAll('\n', '⏎')}`);
// 只要字，没有标记。
export const plainRows = (doc) => paragraphs(doc).map(textOf);
// 和上面一一对应：表格里的格子写明是哪一行，三列以上的再写哪一列，如「负责人 · 电话」；其余是空串。
export const labels = (doc) => paragraphs(doc).map((p) => {
  const tc = ancestor(p, 'w:tc');
  if (!tc || marginOf(p)) return '';
  const tr = ancestor(tc, 'w:tr');
  const words = (cell) => (cell && cell !== tc ? all(cell, 'w:p').map(textOf).join('').trim().slice(0, 20) : '');
  const at = kids(tr, 'w:tc').indexOf(tc);
  const top = kids(ancestor(tr, 'w:tbl'), 'w:tr')[0];
  return [...new Set([words(kids(tr, 'w:tc')[0]), top === tr || kids(tr, 'w:tc').length < 3 ? '' : words(kids(top, 'w:tc')[at])])].filter(Boolean).join(' · ');
});
// 每处标黄：原文，和它前后的几个字（律师靠这个在 Word 里找到它）。
export function yellowList(doc) {
  const tables = all(doc.body, 'w:tbl');
  return paragraphs(doc).flatMap((p) => {
    const text = textOf(p);
    const where = place(p, tables)?.label ?? marginOf(p);
    return yellowRanges(p).map(([s, e]) => ({
      text: text.slice(s, e),
      near: `${where ? `${where}：` : ''}${s > 12 ? '…' : ''}${text.slice(Math.max(0, s - 12), e + 12)}${e + 12 < text.length ? '…' : ''}`,
    }));
  });
}
// 自带版式的页眉上留着律所名的占位；知道了就填上、去黄。以前填的是 olds 里的，跟着改。
export const FIRM = '（律所名称）';
export function letterhead(doc, firm, olds, find) {
  if (!firm) return;
  for (const { p } of marginLines(doc)) {
    if (find(textOf(p), firm).length) continue;
    for (const v of [FIRM, ...olds]) for (const [s, e] of find(textOf(p), v).reverse()) change(p, s, e, firm, false);
    freshBox(p);
  }
}
// 页眉页脚里有没有图片、水印：是不是本所的，程序看不出。
export const pictured = (doc) => [...new Set(doc.margins.filter(({ root }) => ['a:blip', 'v:imagedata', 'v:textpath', 'w:object'].some((t) => all(root, t).length)).map((m) => m.name))];
// 把 pick(文字, 页眉还是页脚) 挑出的字标黄，回挑出的。
export function suspect(doc, pick, find) {
  return paragraphs(doc).flatMap((p) => pick(textOf(p), marginOf(p)).filter((v) => {
    const hits = find(textOf(p), v);
    for (const [s, e] of hits) change(p, s, e, null, true);
    return hits.length;
  }));
}

// 模板是从旧文书改来的：批注、修订、公司名、看不见的页眉页脚都不带进新文书。
const LEFTOVER = /^(docProps\/(app|custom)\.xml|docProps\/thumbnail\..+|word\/(comments\w*|people)\.xml|word\/_rels\/comments\w*\.xml\.rels)$/;
export function scrub(doc) {
  const { files } = doc;
  const rewrite = (path, tag, keep) => {
    if (!files.has(path)) return;
    const root = xmlOf(files, path);
    all(root, tag).filter((n) => !keep(n)).forEach(drop);
    files.set(path, Buffer.from(write(root)));
  };
  const kept = (dir) => (n) => !LEFTOVER.test(attr(n, 'Target').startsWith('/') ? attr(n, 'Target').slice(1) : dir + attr(n, 'Target'));
  rewrite('_rels/.rels', 'Relationship', kept(''));
  rewrite('word/_rels/document.xml.rels', 'Relationship', kept('word/'));
  rewrite('[Content_Types].xml', 'Override', (n) => !LEFTOVER.test(attr(n, 'PartName').slice(1)));
  // 所用模板的路径里常有电脑用户名
  rewrite('word/settings.xml', 'w:attachedTemplate', () => false);
  rewrite('word/_rels/settings.xml.rels', 'Relationship', (n) => !/attachedTemplate$/.test(attr(n, 'Type') ?? ''));
  for (const path of [...files.keys()]) {
    if (LEFTOVER.test(path)) files.delete(path);
    else if (/^word\/(header|footer)\d*\.xml$/.test(path) && !doc.margins.some((m) => m.path === path)) {
      const root = xmlOf(files, path);
      const top = root.kids.find((k) => k.tag);
      top.kids = [el('w:p')];
      files.set(path, Buffer.from(write(root)));
    }
  }
  [doc.root, ...doc.margins.map((m) => m.root)].forEach(settled);
  return doc;
}
// 接受全部修订，去掉批注的记号。
function settled(root) {
  const gone = all(root, 'w:p').filter((p) => kid(kid(kid(p, 'w:pPr') ?? el(''), 'w:rPr') ?? el(''), 'w:del'));
  all(root, 'w:tr').filter((tr) => kid(kid(tr, 'w:trPr') ?? el(''), 'w:del')).forEach((tr) => (kids(tr.up, 'w:tr').length > 1 ? drop(tr) : drop(tr.up)));
  const walk = (n) => {
    n.kids = n.kids.flatMap((k) => {
      if (!k.tag) return [k];
      if (/^w:(del|moveFrom|\w+PrChange|(moveFrom|moveTo|comment)Range(Start|End)|commentReference)$/.test(k.tag)) return [];
      walk(k);
      if (!['w:ins', 'w:moveTo'].includes(k.tag)) return [k];
      k.kids.forEach((x) => { x.up = n; });
      return k.kids;
    });
  };
  walk(root);
  gone.filter((p) => !textOf(p) && p.up.kids.includes(p) && !all(p, 'w:drawing').length && !all(p, 'w:pict').length).forEach(removeParagraph);
}

// 作者、最后修改人这些不带进文书。
export function saveDocx(doc, when = new Date()) {
  const now = when.toISOString().replace(/\.\d+/, '');
  const files = new Map(doc.files);
  files.set('word/document.xml', Buffer.from(write(doc.root)));
  for (const { path, root } of doc.margins) files.set(path, Buffer.from(write(root)));
  if (files.has('docProps/core.xml')) {
    files.set('docProps/core.xml', Buffer.from('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
      `<cp:revision>1</cp:revision><dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>`));
  }
  return zip(files);
}

// ---- 改 ----

const PLAIN = ['rPr', 't', 'tab', 'br', 'cr', 'noBreakHyphen', 'softHyphen', 'lastRenderedPageBreak'].map((t) => `w:${t}`);
const TRACKED = ['w:ins', 'w:del', 'w:moveFrom', 'w:moveTo', 'w:rPrChange', 'w:pPrChange', 'w:trPrChange'];
const TO_FILL = '【待填】';
const brief = (s) => (s.length > 20 ? `${s.slice(0, 20)}…` : s);

function cut(p, k) {
  const hit = runs(p).find(({ s, e }) => s < k && k < e);
  if (!hit) return;
  const text = runText(hit.r);
  const left = clone(hit.r);
  put(left, hit.r, 0);
  setText(left, text.slice(0, k - hit.s));
  setText(hit.r, text.slice(k - hit.s));
}
// 区间 [s, e) 换成 text（null 是不改字），格式照区间里第一个字；yellow 是 true / false / undefined（不动）。
function change(p, s, e, text, yellow) {
  cut(p, e);
  cut(p, s);
  let inside = runs(p).filter((x) => x.s >= s && x.e <= e && x.e > x.s).map((x) => x.r);
  if (text !== null) {
    const rest = text ? inside.slice(1) : inside;
    if (text) setText(inside[0], text);
    rest.forEach(drop);
    inside = text ? [inside[0]] : [];
  }
  if (yellow !== undefined) inside.forEach((r) => setYellow(r, yellow));
}
const wipeIds = (n) => {
  if (!n.kids) return;
  n.attrs = n.attrs.replace(/\s+w14:(?:paraId|textId)="[^"]*"/g, '');
  n.kids.forEach(wipeIds);
};
const without = (n, tags) => { if (n) n.kids = n.kids.filter((k) => !tags.includes(k.tag)); };

function newRun(like, text, yellow) {
  const src = runs(like).find(({ s, e }) => e > s)?.r;
  const pr = kid(src ?? kid(like, 'w:pPr') ?? el(''), 'w:rPr');
  const r = el('w:r');
  if (pr) {
    r.kids.push(clone(pr, r));
    without(r.kids[0], TRACKED);
    bleach(r.kids[0]);
  }
  setText(r, text);
  if (yellow) setYellow(r, true);
  return r;
}
// 照 like 那一段造新段：段落格式和字的格式都跟它一样。
function newParagraph(like, text, yellow) {
  const p = el('w:p', like.attrs);
  const pr = kid(like, 'w:pPr');
  if (pr) {
    p.kids.push(clone(pr, p));
    without(p.kids[0], ['w:sectPr', ...TRACKED]);
    without(kid(p.kids[0], 'w:rPr'), TRACKED);
  }
  if (text) {
    const r = newRun(like, text, yellow);
    r.up = p;
    p.kids.push(r);
  }
  wipeIds(p);
  return p;
}
function newRow(tr, cells, yellow) {
  const row = clone(tr);
  wipeIds(row);
  without(kid(row, 'w:trPr'), ['w:tblHeader', ...TRACKED]);
  kids(row, 'w:tc').forEach((tc, i) => {
    const p = newParagraph(all(tc, 'w:p')[0], cells[i] ?? '', yellow);
    p.up = tc;
    tc.kids = [...tc.kids.filter((k) => k.tag === 'w:tcPr'), p];
  });
  return row;
}
function removeParagraph(p) {
  const blocks = p.up.kids.filter((k) => ['w:p', 'w:tbl'].includes(k.tag));
  const last = p.up.tag === 'w:body' && blocks.at(-1) === p && blocks.at(-2)?.tag === 'w:tbl';
  const only = ['w:tc', 'w:hdr', 'w:ftr'].includes(p.up.tag) && kids(p.up, 'w:p').length === 1;
  // 这几种整段删了 Word 会报修复，只清空文字
  if (last || only || kid(kid(p, 'w:pPr') ?? el(''), 'w:sectPr')) all(p, 'w:r').forEach(drop);
  else drop(p);
}

function locate(text, old) {
  if (!old) throw new Error('缺 old（要换的原文）');
  old = old.replaceAll('⏎', '\n');
  const count = text.split(old).length - 1;
  if (count === 1) return [text.indexOf(old), text.indexOf(old) + old.length];
  // 一字不差找不到时，不计空白再找一次
  const loose = count ? [] : [...text.matchAll(new RegExp([...old.replace(/\s/g, '')].map((c) => c.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('\\s*'), 'g'))];
  if (loose.length === 1) return [loose[0].index, loose[0].index + loose[0][0].length];
  throw new Error(`「${brief(old)}」在这一段里出现 ${count} 次，要正好一次${/[⟦⟧⟪⟫]/.test(old) ? '；原文不带清单上的标记' : ''}`);
}

const OPS = ['fill', 'replace', 'delete', 'highlight', 'unhighlight', 'insert', 'insert_row', 'delete_row', 'leave'];

/**
 * 施加一组改动，位置一律是改之前清单上的编号。不合法就整件不改，把毛病一次说全。
 * fresh：以空白模板为底。没填的占位和空格子由这里标黄，要留白的空格子、留给别人手写的横线和日期写 leave。
 * 否则是改已出的文书：不在黄色处的改动要带 asked（律师点名）。
 * 填了就去黄，没把握的写 highlight: true。
 * handwritten：底稿里没写字的空白都是留给收件人手写的，不标黄。
 */
export function applyEdits(doc, edits, fresh, handwritten) {
  const ps = paragraphs(doc);
  const tables = all(doc.body, 'w:tbl');
  const faults = new Set();
  const plans = new Map(); // 段号 → 段内改动
  const removed = new Set();
  const inserts = [];
  const rows = new Map(); // 要删的行 → 段号
  const left = new Set();
  const rowOf = (i, kind) => {
    const tr = ancestor(ps[i], 'w:tr');
    if (!tr) throw new Error(`不在表格里，用不了 ${kind}`);
    if (kids(tr, 'w:tc').some((tc) => kid(kid(tc, 'w:tcPr') ?? el(''), 'w:vMerge'))) throw new Error('这一行有上下合并的格，不能增删');
    return tr;
  };
  for (const op of edits) {
    try {
      const m = /^p(\d+)(?:#(\d+)|-p?(\d+))?$/.exec(op?.at ?? '');
      if (!m) throw new Error('at 要写成 p3 或 p3#2');
      if (!OPS.includes(op.op)) throw new Error(`没有 ${op.op} 这种改动，只有 ${OPS.join('、')}`);
      const i = Number(m[1]);
      const p = ps[i];
      if (!p || Number(m[3] ?? 0) >= ps.length) throw new Error(`没有这一段，一共到 p${ps.length - 1}`);
      if (m[3] && op.op !== 'leave') throw new Error('一次只能指一段');
      if (m[2] && !['fill', 'highlight', 'unhighlight'].includes(op.op)) throw new Error('这种改动只写段号，不带 #');
      const text = textOf(p);
      const plan = (s, e, value, yellow) => {
        if (!fresh && !op.asked && !['highlight', 'unhighlight'].includes(op.op) && !covered(yellowRanges(p), s, e)) throw new Error('这里不是黄色处。律师点名要改的才能改，并写上 asked');
        const bad = runs(p).find((x) => x.e > s && x.s < e && x.r.kids.some((k) => k.tag && !PLAIN.includes(k.tag)));
        if (bad) throw new Error('这里有脚注、图片或域代码，改不了，留给律师');
        if (!plans.has(i)) plans.set(i, []);
        plans.get(i).push({ s, e, value, yellow });
      };
      if (!fresh && !op.asked && ['delete', 'insert', 'insert_row', 'delete_row'].includes(op.op) && !(op.op === 'delete' && text && covered(yellowRanges(p), 0, text.length))) throw new Error('增删段落和行要律师点名，并写上 asked');
      if (op.op === 'leave') for (let k = i; k <= Number(m[3] ?? i); k++) left.add(k);
      else if (op.op === 'delete') removed.add(i);
      else if (op.op === 'insert') {
        if (typeof op.text !== 'string' || !op.text) throw new Error('缺 text');
        inserts.push({ i, anchor: p, before: op.before, make: newParagraph(p, op.text, op.highlight) });
      } else if (op.op === 'insert_row') {
        const tr = rowOf(i, op.op);
        const width = kids(tr, 'w:tc').length;
        if (!Array.isArray(op.rows) || !op.rows.length || !op.rows.every((r) => Array.isArray(r) && r.length <= width)) throw new Error(`rows 要是一组行，每行最多 ${width} 格`);
        for (const r of op.rows) inserts.push({ i, anchor: tr, before: op.before, make: newRow(tr, r.map(String), op.highlight) });
      } else if (op.op === 'delete_row') rows.set(rowOf(i, op.op), i);
      else if (!text) {
        if (op.op === 'unhighlight') continue;
        const where = place(p, tables);
        if (where && merged(where.tc)) throw new Error('这一格并在上一行里，写了看不见');
        if (op.op === 'replace') throw new Error('这一段是空的，用 fill');
        if (runs(p).some((x) => x.r.kids.some((k) => k.tag && !PLAIN.includes(k.tag)))) throw new Error('这里有图片，改不了');
        if (!fresh && !op.asked) throw new Error('这里不是黄色处。律师点名要改的才能改，并写上 asked');
        plans.set(i, [...(plans.get(i) ?? []), { s: 0, e: 0, value: (op.op === 'fill' && op.text) || TO_FILL, yellow: op.op === 'highlight' || !op.text || !!op.highlight }]);
      } else if (op.op === 'replace') {
        if (typeof op.text !== 'string') throw new Error('缺 text（换成什么；空串是删掉这几个字）');
        plan(...locate(text, op.old), op.text, !!op.highlight);
      } else {
        const holes = slots(p);
        if (m[2] && !holes[m[2] - 1]) throw new Error(`这一段只有 ${holes.length} 个占位`);
        if (op.op === 'fill' && !m[2]) throw new Error('这一段有字，fill 要写占位号，如 p3#1；换原文用 replace');
        const [s, e] = m[2] ? [holes[m[2] - 1].s, holes[m[2] - 1].e] : op.old ? locate(text, op.old) : [0, text.length];
        if (op.op !== 'fill') plan(s, e, null, op.op === 'highlight');
        else if (op.text) plan(s, e, String(op.text), !!op.highlight); // 空串按没填算，留给收尾标黄
      }
    } catch (e) {
      faults.add(`${op?.op ?? '?'} ${op?.at ?? '?'}：${e.message}`);
    }
  }
  for (const [i, list] of plans) {
    if (removed.has(i)) faults.add(`p${i}：又删又改，二选一`);
    const texts = list.filter((x) => x.value !== null).sort((a, b) => a.s - b.s);
    texts.forEach((x, n) => { if (n && (texts[n - 1].e > x.s || texts[n - 1].s === x.s)) faults.add(`p${i}：两处改动重叠，合并成一条`); });
    if (list.some((x) => x.value === null && texts.some((t) => t.s < x.e && x.s < t.e && !(x.s <= t.s && t.e <= x.e)))) faults.add(`p${i}：标记要整个包住改动的地方`);
  }
  for (const [tr, i] of rows) {
    if (ps.some((p, k) => (plans.has(k) || removed.has(k) || inserts.some((x) => x.i === k)) && ancestor(p, 'w:tr') === tr)) faults.add(`p${i}：这一行要删，不能再改里面的字`);
    if (kids(tr.up, 'w:tr').every((x) => rows.has(x))) faults.add(`p${i}：不能把整张表的行全删掉`);
  }
  if (faults.size) throw new Error(`有 ${faults.size} 处写得不对，一处都没有改：\n${[...faults].slice(0, 20).join('\n')}`);

  const empty = !fresh ? [] : ps.filter((p, i) => hollow(p) && !left.has(i) && !removed.has(i) && !all(ancestor(p, 'w:tc'), 'w:p').some((x) => plans.has(ps.indexOf(x))));
  for (const [i, list] of plans) {
    // 先标记（字数不变），再从后往前改字；一处自己写的黄不黄，盖过外面的标记
    for (const x of list.filter((y) => y.value === null).sort((a, b) => a.yellow - b.yellow)) change(ps[i], x.s, x.e, null, x.yellow);
    const marked = (x) => list.some((y) => y.value === null && y.yellow && y.s <= x.s && x.e <= y.e);
    for (const x of list.filter((y) => y.value !== null).sort((a, b) => b.s - a.s)) {
      if (x.e > x.s) change(ps[i], x.s, x.e, x.value, x.yellow || marked(x));
      else {
        const r = newRun(ps[i], x.value, x.yellow);
        r.up = ps[i];
        ps[i].kids.push(r);
      }
    }
  }
  for (const p of empty) {
    const r = newRun(p, TO_FILL, true);
    r.up = p;
    p.kids.push(r);
  }
  const tail = new Map();
  for (const { anchor, before, make } of inserts) {
    if (before) put(make, anchor, 0);
    else {
      put(make, tail.get(anchor) ?? anchor, 1);
      tail.set(anchor, make);
    }
  }
  for (const i of [...plans.keys(), ...removed, ...inserts.map((x) => x.i)]) freshBox(ps[i]);
  removed.forEach((i) => removeParagraph(ps[i]));
  [...rows.keys()].forEach(drop);
  const touched = new Set([...plans.keys()].map((i) => ps[i]));
  inserts.forEach(({ make }) => (make.tag === 'w:p' ? [make] : all(make, 'w:p')).forEach((p) => touched.add(p)));
  // 说了留白的段，只放过等人手写的空白和横线，XX 照标；改已出的文书时，还没标黄的空白是上次就留着的
  const byHand = new Set([...left].map((i) => ps[i]));
  markSlots(fresh ? paragraphs(doc) : [...touched], (p, x) => !(x.blank && (!fresh || handwritten)) && !(byHand.has(p) && (x.blank || /^[_＿]/.test(x.text))));
}

// 文本框改了，备用的那份就过时了，去掉
function freshBox(p) {
  const box = ancestor(p, 'mc:AlternateContent');
  if (box) without(box, ['mc:Fallback']);
}

// 把写着这些值的地方标黄。find 回一个值在一段字里的位置。
export function paint(doc, values, find) {
  for (const p of paragraphs(doc)) for (const v of values) for (const [s, e] of find(textOf(p), v)) change(p, s, e, null, true);
}
// 律师定了：黄色处写着 olds 里任一说法的，换成 value、去黄。回改了几处。
export function settle(doc, olds, value, find) {
  let count = 0;
  for (const p of paragraphs(doc)) {
    for (const [from, to] of yellowRanges(p).reverse()) {
      const hits = olds.flatMap((v) => find(textOf(p), v)).filter(([s, e]) => s >= from && e <= to).sort((a, b) => b[0] - a[0] || b[1] - a[1]);
      let edge = Infinity;
      for (const [s, e] of hits) {
        if (e > edge || runs(p).some((x) => x.e > s && x.s < e && x.r.kids.some((k) => k.tag && !PLAIN.includes(k.tag)))) continue;
        change(p, s, e, value, false);
        edge = s;
        count++;
      }
    }
  }
  return count;
}

// 别处写的 Word：没填的占位标黄，回标了几处。等着手签的线、盖章时手写的日期不算。
export function markBlanks(doc) {
  const ps = paragraphs(doc);
  return markSlots(ps, (p, x) => !/(签字|签名|签章|盖章|签收)[^。]{0,8}$/.test(textOf(p).slice(0, x.s).replace(/\s/g, '')) && !(x.blank && textOf(p).trim() === x.text.trim()));
}
function markSlots(ps, wanted = () => true) {
  let count = 0;
  for (const p of ps) {
    for (const x of slots(p)) {
      const { s, e } = x;
      const plain = !runs(p).some((y) => y.e > s && y.s < e && y.r.kids.some((k) => k.tag && !PLAIN.includes(k.tag)));
      if (!plain || covered(yellowRanges(p), s, e) || !wanted(p, x)) continue;
      change(p, s, e, null, true);
      count++;
    }
  }
  return count;
}

export const STYLES = ['标题', '称谓', '小标题', '正文', '落款'];
// 没有空白模板时，用默认版式从头写。⟪ ⟫ 里的字和【…】标黄。
export function compose(doc, draft) {
  const names = new Map(all(parseXml(doc.files.get('word/styles.xml').toString('utf8')), 'w:style').map((s) => [attr(kid(s, 'w:name'), 'w:val'), attr(s, 'w:styleId')]));
  const made = draft.map(({ style = '正文', text }, i) => {
    if (!STYLES.includes(style)) throw new Error(`第 ${i + 1} 段：style 只有 ${STYLES.join('、')}`);
    if (typeof text !== 'string' || /[\r\n]/.test(text)) throw new Error(`第 ${i + 1} 段：text 要是一段文字，不换行`);
    if (!/^[^⟪⟫]*(⟪[^⟪⟫]+⟫[^⟪⟫]*)*$/.test(text)) throw new Error(`第 ${i + 1} 段：⟪ ⟫ 没有成对`);
    const p = el('w:p', '', el('w:pPr', '', el('w:pStyle', ` w:val="${names.get(`文书${style}`)}"`),
      ...(style.endsWith('标题') ? [el('w:keepNext')] : []), ...(style === '标题' && i ? [el('w:pageBreakBefore')] : [])));
    for (const part of text.split(/(⟪[^⟫]+⟫)/)) {
      if (!part) continue;
      const r = el('w:r');
      setText(r, part.replace(/[⟪⟫]/g, ''));
      if (part.startsWith('⟪')) setYellow(r, true);
      r.up = p;
      p.kids.push(r);
    }
    p.up = doc.body;
    return p;
  });
  if (!made.length) throw new Error('draft 是空的');
  doc.body.kids = [...made, ...doc.body.kids.filter((k) => k.tag === 'w:sectPr')];
  markSlots(made);
}

// ---- 清空旧案内容 ----

// 脚注、尾注不算正文，列清单时不管；清旧内容时一处都不能漏。
const notesOf = (doc) => [...doc.files.keys()].filter((path) => /^word\/(footnotes|endnotes)\.xml$/.test(path)).map((path) => ({ path, root: xmlOf(doc.files, path) }));
export const everyRow = (doc) => [...plainRows(doc), ...notesOf(doc).flatMap(({ root }) => all(root, 'w:p').map(textOf))].filter((x) => x.trim());
// 不在段落里、翻正文看不到的字：图片说明、水印、链接提示、图表。
const IN_TAGS = /(\s(?:descr|title|alt|string|w:tooltip|w:name|w:anchor)="|<w:(?:alias|tag)\s+w:val=")([^"]*)"/g;
const IN_DRAWINGS = /(<(?:a:t|c:v)(?:\s[^>]*)?>)([^<]*)/g;
const LINKS = /<Relationship\s[^>]*TargetMode="External"[^>]*>/g;
const plainly = (s) => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&');
export const hiddenRows = (doc) => [...doc.files].filter(([path]) => /\.(xml|rels)$/.test(path) && !/(styles|fontTable|theme\d*|numbering|settings)\.xml$/.test(path)).flatMap(([path, buf]) => {
  const text = buf.toString('utf8');
  const links = [...text.matchAll(LINKS)].map(([tag]) => { try { return decodeURI(tag); } catch { return tag; } });
  return [...[...text.matchAll(IN_TAGS), ...text.matchAll(IN_DRAWINGS)].map(([, , value]) => value), ...links, ...(path.startsWith('customXml/') ? text.split(/<[^>]+>/) : [])].map(plainly);
}).filter((x) => x.trim());
const escaped = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
// 把 list 里的 { text, blank } 都换成 blank：正文、页眉页脚、脚注，文本框的备用那份，图片说明、水印、图表和链接里的也算。回新的 Word、哪几样清不掉（多半拆在两段里）、脚注里有没有清过。
export function blankOut(doc, list, find) {
  const pairs = [...list].sort((a, b) => b.text.length - a.text.length);
  const notes = notesOf(doc);
  for (const root of [doc.root, ...doc.margins.map((m) => m.root), ...notes.map((x) => x.root)]) {
    for (const p of all(root, 'w:p')) for (const { text, blank } of pairs) for (const [s, e] of find(textOf(p), text).reverse()) change(p, s, e, blank);
  }
  const noted = notes.some(({ root }) => all(root, 'w:p').some((p) => pairs.some(({ blank }) => textOf(p).includes(blank))));
  for (const { path, root } of notes) doc.files.set(path, Buffer.from(write(root)));
  const files = unzip(saveDocx(doc));
  const swap = (s) => pairs.reduce((now, { text, blank }) => now.replaceAll(escaped(text), escaped(blank)), s);
  let words = '';
  for (const [path, buf] of files) {
    if (!/\.(xml|rels)$/.test(path)) continue;
    const text = buf.toString('utf8')
      .replace(IN_TAGS, (_, key, value) => `${key}${swap(value)}"`)
      .replace(IN_DRAWINGS, (_, tag, value) => tag + swap(value))
      .replace(LINKS, (tag) => pairs.reduce((now, { text: old }) => now.replaceAll(escaped(old), '').replaceAll(encodeURI(old), ''), tag));
    files.set(path, Buffer.from(text));
    words += `${text.replace(/<\/w:p>/g, '\n').replace(/<[^>]+>/g, '')}\n`;
  }
  return { buf: zip(files), noted, stuck: pairs.filter(({ text }) => find(words, text).length).map((x) => x.text) };
}
