// 依据：每份文书用到的值都带着原文那句话，存在那份文书名下。写下一份时由程序回原件核对，不靠一张总表。
import { statSync } from 'node:fs';
import { join } from 'node:path';
import { filePages } from './read.mjs';
import { DOCS, KINDS, caseFiles, labelsOf, localText, nfc, rowsOf, writtenOf } from './store.mjs';

// ---- 比较 ----

// 不计空白、全角半角、千分号和引号。
const plainChar = (s) => s.normalize('NFKC').replace(/[\s"'“”‘’⟪⟫]/g, '');
const thousands = /(?<=\d),(?=\d{3}(?!\d))/g; // 只认半角的；全角逗号是断句
export const norm = (s) => plainChar(String(s ?? '').replace(thousands, ''));
// text（已 norm）里这个值在哪几处。数字要整个对上：有 15000元 不等于有 5000元；单个汉字也不能是从词里抠出来的。
const sort = (ch) => (/[\d.]/.test(ch) ? '数' : /\p{L}/u.test(ch) ? '字' : '');
function places(text, value) {
  const v = norm(value);
  const loose = v.length > 1;
  const apart = (a, b) => !a || sort(a) !== sort(b) || !sort(a) || (loose && sort(a) === '字');
  const out = [];
  for (let i = v ? text.indexOf(v) : -1; i >= 0; i = text.indexOf(v, i + 1)) if (apart(text[i - 1], v[0]) && apart(text[i + v.length], v.at(-1))) out.push([i, i + v.length]);
  return out;
}
export const has = (text, value) => places(text, value).length > 0;
// 同上，但回原文里的位置，好在 Word 里标黄和改字。
export function spans(raw, value) {
  let text = '';
  const at = [];
  const commas = new Set([...raw.matchAll(thousands)].map((m) => m.index));
  for (let i = 0; i < raw.length; i++) {
    for (const ch of commas.has(i) ? '' : plainChar(raw[i])) {
      text += ch;
      at.push(i);
    }
  }
  return places(text, value).map(([s, e]) => [at[s], at[e - 1] + 1]);
}

const NUM = '零一二三四五六七八九';
const chineseDate = (s) => s.replace(/([〇○零一二三四五六七八九]{4})年([一二三四五六七八九十]{1,3})月(?:([一二三四五六七八九十]{1,3})日)?/g, (_, y, m, d) => {
  const digits = (x) => [...x].map((ch) => Math.max(0, NUM.indexOf(ch))).join('');
  const count = (x) => (x.includes('十') ? Number(digits(x.split('十')[0]) || 1) * 10 + Number(digits(x.split('十')[1])) : Number(digits(x)));
  return `${digits(y)}年${count(m)}月${d ? `${count(d)}日` : ''}`;
});
export const plainDate = (s) => chineseDate(s).replace(/(?<!\d)(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?!\d)/g, '$1年$2月$3日').replace(/([年月])0(?=\d)/g, '$1');
const plain = (s) => plainDate(norm(s));
export const same = (a, b) => plain(a) === plain(b);
// 本地识别没把握的字换成对不上的记号；两截数字中间空着，可能漏认了一位，也不连起来。
const clear = (s) => plainDate(norm(s.replace(/⟪[^⟫]*⟫/g, '\u0001').replace(/(\d)[ \t]+(?=\d)/g, '$1\u0001')));

// ---- 已出的文书 ----

export const filesIn = (c, kinds) => kinds.flatMap((kind) => caseFiles(c, kind).map((f) => ({ name: nfc(`${kind}/${f.name}`), path: f.path, kind })));
const outputs = (c) => c.modules.flatMap((m) => m.nodes.filter((n) => n.file && n.state !== 'todo').map((n) => ({ m, n })));
const isWord = ({ n }) => n.file.endsWith('.docx');
// 已出的 Word。认领的 PDF 和照片改不了，当文件读，见 allFiles。
export const docsOf = (c) => outputs(c).filter(isWord);
const scansOf = (c) => outputs(c).filter((x) => !isWord(x)).map(({ n }) => ({ name: n.file, path: join(c.folder, ...n.file.split('/')), kind: DOCS }));
// 认领成文书的，材料里那份不再列，免得律师改过文书以后两份打架。
export const allFiles = (c) => {
  const claimed = new Set(outputs(c).map(({ n }) => n.from));
  return [...filesIn(c, KINDS).filter((f) => !claimed.has(f.name)), ...scansOf(c)];
};
const bare = (row) => row.replace(/[⟪⟫]/g, '');
const yellows = (row) => [...row.matchAll(/⟪([^⟫]*)⟫/g)].map((x) => x[1]);
const stillYellow = (row, value) => yellows(row).some((y) => has(norm(y), value));

// 和写出时留的那份比，哪几行是律师动过的，回第几行。没留过的（旧版本写的）当作没动过。
export function changed(c, n) {
  const wrote = writtenOf(c.folder, n.file);
  if (!wrote) return new Set();
  const left = new Map();
  for (const line of wrote.map(bare)) left.set(line, (left.get(line) ?? 0) + 1);
  const touched = new Set();
  const margin = (line) => /^页[眉脚]：/.test(line);
  const early = !wrote.some(margin); // 0.4.14 以前没留页眉页脚
  rowsOf(c.folder, n.file).map(bare).forEach((line, i) => {
    if (early && margin(line)) return;
    if (left.get(line)) left.set(line, left.get(line) - 1);
    else if (line.trim()) touched.add(i);
  });
  return touched;
}
// 律师动过、现在不黄的字，表格里的带上行列名。
export const lawyerRows = (c, n) => [...changed(c, n)].map((i) => {
  const text = rowsOf(c.folder, n.file)[i].replace(/⟪[^⟫]*⟫/g, '');
  const label = labelsOf(c.folder, n.file)[i];
  return /[\p{L}\p{N}]/u.test(text) ? `${label && `${label}：`}${text.slice(0, 150)}` : '';
}).filter(Boolean);
// 律师把 value 换成了什么：照它前后的几个字去找；整格只有这个值的，看同一行。
function swapped(c, n, value) {
  const wrote = writtenOf(c.folder, n.file)?.map(bare) ?? [];
  const rows = rowsOf(c.folder, n.file);
  const touched = [...changed(c, n)];
  for (const [i, line] of wrote.entries()) {
    for (const [s, e] of rows.some((r) => bare(r) === line) ? [] : spans(line, value)) {
      const [before, after] = [line.slice(Math.max(0, s - 6), s), line.slice(e, e + 6)];
      for (const at of rows.length === wrote.length ? touched.filter((x) => x === i) : before || after ? touched : []) {
        const now = bare(rows[at]);
        const from = before ? now.indexOf(before) + before.length : 0;
        const to = after ? now.indexOf(after, from) : now.length;
        const next = now.slice(from, to).trim();
        if ((before && !now.includes(before)) || to < from || !next || next.length > Math.max(40, value.length * 3) || same(next, value) || stillYellow(rows[at], next)) continue;
        return { value: next, quote: now };
      }
    }
  }
  return null;
}
export const open = (e) => !!(e.others?.length || e.unsure);
// 还等着律师定的：值还在、还黄着。律师在 Word 里去了黄，就是定了。
export const waiting = (c, n) => (n.used ?? []).filter((e) => open(e) && rowsOf(c.folder, n.file).some((row) => stillYellow(row, e.value)));

// 律师定过的、前面文书用过的，照名称取出来。律师的话最先，其次是律师在 Word 里改的、去黄认可的，再是最近用过的。
export function carried(c, name, except) {
  const said = c.decided.find((d) => d.name === name);
  const mine = said && { name, value: said.value, source: `律师 ${said.on}`, settled: true };
  const uses = docsOf(c).filter(({ n }) => n !== except).sort((a, b) => (b.n.on ?? '').localeCompare(a.n.on ?? ''))
    .flatMap(({ n }) => (n.used ?? []).filter((e) => e.name === name).map((e) => ({ n, e })));
  if (said) {
    // 定过以后又在 Word 里改成了没问过的说法：照新改的，再问一次
    for (const { n, e } of uses) {
      const next = swapped(c, n, e.value);
      if (next && ![said.value, ...said.was].some((v) => same(v, next.value))) return { name, ...next, source: `${n.file}（律师改过）`, others: [{ value: mine.value, source: mine.source }] };
    }
    return mine;
  }
  for (const { n, e: { was: earlier, ...e } } of uses) {
    if (earlier) return { ...e, source: `${n.file}（律师改过）`, others: earlier }; // 后来又重出过，还没问过
    const next = swapped(c, n, e.value);
    const was = { value: e.value, source: e.source, quote: e.quote };
    if (next) return { name, ...next, source: `${n.file}（律师改过）`, ...(open(e) ? { settled: true } : { others: [was] }) };
    const row = rowsOf(c.folder, n.file).find((r) => has(norm(r), e.value));
    if (open(e) && row && !waiting(c, n).some((w) => w.name === name)) return { name, value: e.value, source: `${n.file}（律师去黄认可）`, quote: bare(row).slice(0, 120), settled: true };
  }
  const { e } = uses.find((u) => !open(u.e)) ?? uses[0] ?? {};
  return e && { ...e };
}

// ---- 回原件核对 ----

const fail = (item, why) => ({ ...item, unsure: true, why });

// 值要在原文那句话里，那句话要在出处的文件里；扫描件没有现成的字，用本机识别的字对值。对不上的记为 unsure，写进文书标黄。
export async function check(c, item, depth = 0) {
  if (item.settled) return item;
  const { value, quote } = item;
  const source = norm(item.source);
  const inQuote = quote && value.split(/[、，；。;]/).every((x) => !norm(x) || has(plain(quote), plain(x)));
  if (source.startsWith('律师')) return has(plain(`${item.source}${quote ?? ''}`), plain(value)) ? item : fail(item, '写的律师原话里没有这个值');

  const doc = docsOf(c).find(({ n }) => source.includes(norm(n.file)));
  if (doc) return checkDoc(c, item, doc.n, depth);

  const files = [...filesIn(c, KINDS), ...scansOf(c)].filter((f) => source.includes(norm(f.name))); // 早先的依据可能写着后来才认领的那份材料
  if (!files.length) return fail(item, '出处不是案件里的文件');
  let why = '';
  for (const f of files) {
    const named = [...item.source.matchAll(/第\s*(\d+)\s*页/g)].map((x) => Number(x[1]));
    let pages;
    try {
      pages = await filePages(f.path, { ...localText(c), ...(named.length && { until: Infinity }) }, named);
    } catch (e) {
      why = e.message;
      continue;
    }
    const typed = pages.filter((p) => !p.how);
    const text = plain(typed.map((p) => p.text).join('\n'));
    const parts = (quote ?? '').split(/…+|\.{3,}|⏎/).map(plain).filter(Boolean);
    const short = plain(value).length < 6 && plain(quote).length <= plain(value).length;
    // 表格里的金额常不带「元」，整份文件都没有别的单位才算对得上
    const sum = /\d元$/.test(norm(value)) && !/[百千万亿]元/.test(text) && has(plain(quote), plain(value).slice(0, -1));
    if (parts.length && !short && parts.every((x) => has(text, x)) && (inQuote || sum)) return item;
    const scans = pages.filter((p) => p.how && p.how !== 'skip');
    const seen = scans.map((p) => clear(p.text)).join('\n');
    if (scans.length && (!quote || inQuote) && nfc(value).split(/[、，；。;]/).every((x) => !norm(x) || has(seen, plain(x)))) return item;
    why = scans.length ? '本机识别的字对不上或认不清，请对照原件' : !quote ? '没有写原文' : !parts.every((x) => has(text, x)) ? '文件里没有这句原文' : '这句原文里没有这个值';
  }
  return fail(item, why);
}
// 出处是前面的文书：律师动过的照律师的；模型写的不能单独作依据，顺着当时的出处回原件。
async function checkDoc(c, item, n, depth) {
  const rows = rowsOf(c.folder, n.file).filter((r) => has(plain(bare(r)), plain(item.value)));
  if (!rows.length) return fail(item, '那份文书里没有这个值');
  if (rows.every((r) => stillYellow(r, item.value))) return fail(item, '在那份文书里还黄着');
  if (!n.used && !n.from) return fail(item, '那份文书是旧版本写的，查不到出处');
  const mine = n.used?.find((e) => same(e.value, item.value));
  if (mine && open(mine)) return { ...item, settled: true }; // 律师去了黄
  if (mine?.was) return { ...item, others: mine.was };
  if (mine && depth < 5) return check(c, { ...item, source: mine.source, quote: mine.quote }, depth + 1);
  const all = rowsOf(c.folder, n.file);
  // 律师在别处办好的成品：和材料一样，要抄得出包含这个值的原话
  if (n.from && !(item.quote && has(plain(item.quote), plain(item.value)) && has(plain(all.map(bare).join('\n')), plain(item.quote)))) return fail(item, '那份文书里没有这句原文');
  const was = [...changed(c, n)].some((i) => rows.includes(all[i]) && !stillYellow(all[i], item.value)) && n.used?.find((e) => e.name === item.name && !open(e));
  return was && !item.others?.length ? { ...item, others: [{ value: was.value, source: was.source, quote: was.quote }] } : item;
}

// 上次写文书以后才放进案件的文件，里面可能有新说法。
export function newerFiles(c) {
  const last = docsOf(c).map(({ n }) => n.on ?? '').sort().at(-1);
  return last ? allFiles(c).filter((f) => f.kind === '材料' && statSync(f.path).ctimeMs > Date.parse(last)).map((f) => f.name) : [];
}
