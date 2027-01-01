// 出文书：给写文书的子 agent 备料，再把它写好的改动落成 Word。值从哪来、对不对，见 evidence.mjs。
import { spawn } from 'node:child_process';
import { appendFileSync, existsSync, readFileSync } from 'node:fs';
import { basename, join } from 'node:path';
import { FACTS, docOf, templateUrl } from './builtin.mjs';
import { FIRM, applyEdits, compose, countBlanks, labels, letterhead, listing, openDocx, paint, pictured, rows, saveDocx, scrub, settle, suspect } from './docx.mjs';
import { FIRM_MORE, FIRM_SOURCE, allFiles, carried, changed, check, docsOf, filesIn, firmFacts, has, lawyerSaid, lawyerBits, lawyerRows, newerFiles, norm, open, same, spans, waiting, withFirm } from './evidence.mjs';
import { offers, peopleDue, peopleIn, peopleLines, peopleText, peopleToAsk } from './firm.mjs';
import { courtSays, learn } from './intake.mjs';
import { guard, hintText, hints, maybeText, pendingText } from './claims.mjs';
import { factual, fixedOf, isPractice, isPromise, isRoster, isRoutine, isSystem } from './fixed.mjs';
import { fixPath } from './names.mjs';
import { filePages, paged } from './read.mjs';
import { flowOf } from './flows.mjs';
import { DATA, FIRMS, foreignIn, isBuiltin, named, shownName, sum, templateFor, templateOf, templatesIn, writtenWith } from './templates.mjs';
import { DOCS, INBOX, KINDS, caseFiles, fileFor, garbled, keepWritten, labelsOf, localText, nfc, replaceDoc, rowsOf, scanMode, today, where, wordLock, writtenOf } from './store.mjs';

const FIRM_FACTS = ['管理人机构', '清算组机构'];
const LAYOUT = templateUrl('律所默认版式.docx');

// ---- 案件里的文件 ----

export const garbledText = (c) => {
  const n = garbled(c);
  return n ? `有 ${n} 个文件名是乱码（解压时弄坏的）：先调一次 import_files，只给 case，名字和记下的出处就会改回来` : '';
};
export const waitingFiles = (c) => filesIn(c, [INBOX]); // 能读，但分好类以前不当依据
const unsorted = (c, todo) => {
  const list = waitingFiles(c).map((f) => `- ${f.name}`);
  return list.length ? `还没分类的文件，${todo}：\n${list.join('\n')}` : '';
};
export const OLD = `${DOCS}/旧版`;
export const oldDocs = (c) => caseFiles(c, OLD).map((f) => ({ name: nfc(`${OLD}/${f.name}`), path: f.path }));
export function caseFile(c, input) {
  const given = nfc(input).replaceAll('\\', '/');
  if (given.startsWith(`${OLD}/`)) { // 只给看，不当依据
    const old = oldDocs(c).find((f) => f.name === given);
    if (!old) throw new Error(`「${OLD}」里没有「${input}」。path 只写「${OLD}」可以列出来`);
    return old.path;
  }
  const files = [...allFiles(c).filter((f) => f.kind !== DOCS), ...waitingFiles(c), ...c.modules.flatMap((m) => m.nodes.filter((n) => n.file).map((n) => ({ name: n.file, path: join(c.folder, ...n.file.split('/')) })))];
  const want = files.some((f) => f.name.endsWith(given)) ? given : nfc(fixPath(given)); // 模型手里可能还是改名前的乱码
  const hits = files.filter((f) => f.name === want);
  const near = hits.length ? hits : files.filter((f) => f.name.endsWith(`/${want}`));
  const found = near.length ? near : filesIn(c, KINDS).filter((f) => f.name === want); // 已认领成文书的那份材料
  if (found.length !== 1) throw new Error(`案件里${found.length ? '有几份' : '没有'}「${input}」。不带 path 调用可以列出全部文件`);
  return found[0].path;
}
// 在材料、指引和已出的文书里找几种说法，一行一处。
export async function search(c, words) {
  const want = words.map(norm).filter(Boolean);
  if (!want.length) throw new Error('find 是空的');
  // 前面的文书：律师动过的注明，还黄着的留着 ⟪⟫
  const lines = docsOf(c).flatMap(({ n }) => {
    const touched = changed(c, n);
    const label = labelsOf(c.folder, n.file);
    return rowsOf(c.folder, n.file).flatMap((row, i) => (want.some((w) => norm(label[i] + row).includes(w)) && row ? [`${n.file}${touched.has(i) ? '（律师改过）' : ''}｜${label[i] && `${label[i]}：`}${row.slice(0, 400)}`] : []));
  });
  const blind = [];
  const later = [];
  const ocr = localText(c);
  const look = scanMode() === '模型看图';
  for (const f of allFiles(c).filter((x) => x.kind !== '模板')) {
    let pages;
    try {
      pages = await filePages(f.path, ocr);
    } catch (e) {
      blind.push(`${f.name}（${e.message}）`);
      continue;
    }
    for (const [how, list, why] of [['look', blind, '扫描件或照片，要用 path 看图'], ['fail', blind, '本地识别不了，请告诉律师'], ['wait', later, '还没认']]) {
      const at = pages.flatMap((x, i) => (x.how === how || (how === 'look' && (x.poor || (look && x.how === 'ocr' && !x.text))) ? [i + 1] : []));
      if (at.length) list.push(`${f.name}${pages.length > 1 || /\.pdf$/i.test(f.name) ? ` 第${at.join('、')}页` : ''}（${why}）`);
    }
    // PDF 会在句子中间断行，所以连着看两行
    const all = pages.flatMap((x, i) => x.text.split(/\n+/).map((row) => ({ row, scan: look && x.how === 'ocr' ? `（扫描件${pages.length > 1 ? `第${i + 1}页` : ''}）` : '' })));
    const text = all.map((x) => x.row);
    text.forEach((row, i) => {
      const [one, two] = [row, text[i + 1] ?? ''].map((x) => norm(x.replace(/[⟪⟫]/g, '')));
      const hit = want.some((w) => one.includes(w) || ((one + two).includes(w) && !two.includes(w)));
      if (hit) lines.push(`${f.name}${all[i].scan}｜${[text[i - 1], row, text[i + 1]].filter(Boolean).join(' ⏎ ').slice(0, 400)}`);
    });
  }
  return [lines.length ? lines.join('\n') : '有文字的文件里都没找到。', lines.some((l) => /^[^｜]*（扫描件(第\d+页)?）｜/.test(l)) ? '标着「扫描件」的是本机认的字，只用来定位，要用时用 path 看那一页的图。' : '', blind.length ? `没有搜到这几份（或认得不清楚），要自己看：\n${blind.join('\n')}` : '', later.length ? `本地识别这次没认完，用同样的说法再搜一次会接着认：\n${later.join('\n')}` : '', unsorted(c, '没有搜')].filter(Boolean).join('\n\n');
}

// ---- 每份文书的依据 ----

const sayings = (list = []) => list.map((o) => `「${o.value}」（${o.source}）`).join('、');
const entryLine = (e) => `- ${e.name}：${e.value}（${e.source}）${e.quote ? `「${e.quote.slice(0, 160)}」` : ''}`;
// 律师问某个值从哪来时，读这份文书，末尾就是。
export function readDoc(c, n) {
  const touched = changed(c, n);
  return [...rowsOf(c.folder, n.file).map((row, i) => (touched.has(i) ? `（律师改过）${row}` : row)),
    n.used?.length && `\n写出时的依据：\n${n.used.map((e) => `${entryLine(e)}${e.unsure ? '；没和原件核对上' : ''}${e.others?.length ? `；另有：${sayings(e.others)}` : ''}`).join('\n')}`].filter(Boolean).join('\n');
}
// 要律师定的：几处说法不一致，这份文书用到了，Word 里还黄着。
// several：几个都写在里面，律师可以答「都对」。
export const asks = (c, n) => waiting(c, n).filter((e) => e.others?.length).flatMap((e) => {
  const many = plenty(rowsOf(c.folder, n.file), labelsOf(c.folder, n.file), e, n.used);
  return many?.clear ? [] : [{ name: e.name, options: [e, ...e.others].map(({ value, source }) => ({ value, source })), ...(many && { several: true }) }];
});

// 一份文书通常要用到哪些。没有清单的，带上几乎每份都要写的。
const COMMON = ['债务人名称', '受理法院', '破产申请人', '受理破产申请日期', '受理裁定书案号', '案号', '指定管理人决定书案号', '管理人机构', '管理人负责人'];
const needed = (node) => docOf(node).facts ?? COMMON;

// 名单类的一项一条，同名不算说法不一致，也不自动带到下一份：每份都要照原件补全。律师定过的除外。
// 清单外的名称，前面的文书里已经记过几个的，也算。
const only = (name) => (Object.hasOwn(FACTS, name) && !FACTS[name].list) || Object.hasOwn(firmFacts(), name);
const times = (used, name) => (used ?? []).filter((e) => e.name === name).length;
const listed = (c, name) => !c.decided.some((d) => d.name === name) && (!!FACTS[name]?.list || (!only(name) && docsOf(c).some(({ n }) => times(n.used, name) > 1)));
// 清单外的名称，本来就有几个（几名职工、几笔工资）和一处几种说法，交来时一个样，只能看怎么写的。
// 写进去的不到两个，就是几种说法，回空。写进去几个的，一串连着写（chain）、三个以上隔一样远各占一行（一人一段），或出自同一份材料、写在一行、相邻两行、表格同一列，才认准（clear）是几个；其余的问律师。
function plenty(lines, names, e, used) {
  if (!e.others?.length || only(e.name)) return null;
  const all = [e, ...e.others];
  const values = [...new Set(all.map((x) => norm(x.value)))].sort((a, b) => b.length - a.length);
  if (values.some(tiny)) return null;
  // 换成记号，长的先换：「李某甲」里的「李某」不算写了
  const mark = (i) => `\u0002${i}\u0003`;
  const marked = lines.map((line) => values.reduce((t, v, i) => t.replaceAll(v, mark(i)), norm(line)));
  const there = values.map((_, i) => mark(i)).filter((x) => marked.some((line) => line.includes(x)));
  if (there.length < 2) return null;
  const whole = (text) => there.every((x) => text.includes(x));
  const chain = marked.some((line) => (line.match(/\u0002\d+\u0003(?:(?:[、,;和及与]|以及)\u0002\d+\u0003)+/g) ?? []).some(whole));
  const one = (lines) => lines.every((line) => there.some((x) => line.includes(x))) && whole(lines.join('\n'));
  const steps = there.length < 3 ? [] : marked.map((_, i) => i + 1).slice(0, 40);
  const apart = steps.some((step) => marked.some((_, row) => one(there.map((_, i) => marked[row + i * step] ?? ''))));
  const column = (row) => (names[row] ?? '').split(' · ').at(-1);
  const near = marked.some((line, row) => whole(line)
    || (!names.slice(row, row + there.length).some(Boolean) && whole(marked.slice(row, row + there.length).join('\n')))
    || (column(row) && whole(marked.filter((_, x) => column(x) === column(row)).join('\n'))));
  const from = new Set(all.map((x) => norm(x.source).replace(/第[\d、-]+页/g, '')));
  // 有一个正好是别的信息的值，可能是碰巧写着
  const shared = (used ?? []).some((x) => x.name !== e.name && values.some((v) => same(v, x.value)));
  return { chain, clear: chain || apart || (from.size === 1 && !shared && near) };
}
const tiny = (v) => norm(v).length <= 3 && /\d/.test(v); // 太短的数字到处都有
// 律所在这份文书里叫什么。清单里没有的也要知道，页眉和落款用得上。
const firmFact = (node) => FIRM_FACTS.find((name) => needed(node).includes(name)) ?? FIRM_FACTS[0];
const alsoFirm = (node) => new Set([...needed(node), firmFact(node), ...FIRM_MORE]);

// 本案还没定沿用律所信息里的哪几位，写哪几份以前要先问。
export function askPeople(c) {
  const groups = peopleToAsk(c);
  return { groups, before: (node) => groups.some((g) => g.names.some((name) => needed(node).includes(name))) };
}

// 核对交来的值，再配上律师定过的、前面用过的。要认字，可能要几秒，所以在占住案件文件以前做。
export async function weigh(c, node, items = []) {
  const entries = new Map();
  const passed = [];
  for (const item of items) {
    const [name, value, source, quote] = [item?.name, item?.value, item?.source, item?.quote].map(nfc);
    if (!name || !value || !source) throw new Error('values 每条都要有 name、value、source、quote');
    const one = await check(c, { name, value, source, ...(quote && { quote }) });
    const key = listed(c, name) ? `${name}|${norm(value)}` : name;
    const main = entries.get(key);
    if (item.yields) passed.push(one);
    else if (!main) entries.set(key, one);
    else if (same(main.value, value)) {
      if (main.unsure && !one.unsure) entries.set(key, { ...one, ...(main.others && { others: main.others }) }); // 别的材料里看得清
    } else if (!main.others?.some((o) => same(o.value, value))) (main.others ??= []).push({ value, source, ...(quote && { quote }), ...(one.unsure && { unsure: true, why: one.why }) });
  }
  const auto = [];
  // 人照律师勾选的来，材料里有别人也不添
  const people = peopleIn(c, needed(node));
  const who = new Set(people.map((e) => e.name));
  for (const [key, e] of entries) {
    if (!who.has(e.name)) continue;
    const mine = people.filter((x) => x.name === e.name);
    if (!e.value.split(/[、，；;]/).every((v) => mine.some((x) => has(norm(v), x.value)))) throw new Error(`「${e.name}」律师已定为「${mine.map((x) => x.value).join('、')}」，照它写。材料里写的是别人的，在结果里提一句，由律师定`);
    entries.delete(key);
  }
  auto.push(...people);
  for (const name of new Set([...alsoFirm(node), ...entries.keys()])) {
    if (who.has(name) || listed(c, name.split('|')[0])) continue;
    const before = withFirm(c, name, node, (x) => courtSays(c, x));
    if (!before) continue;
    const old = open(before) ? before : await check(c, before);
    const now = entries.get(name);
    if (!now) {
      if (!old.unsure) auto.push(old);
    } else if (same(now.value, old.value)) {
      if (old.settled || (now.unsure && !old.unsure)) entries.set(name, old);
      else if (old.others) now.others = old.others;
    } else if (old.settled && old.source.startsWith('律师')) throw new Error(`「${name}」律师已定为「${old.value}」，照它写${only(name) ? '' : '。本来就不止一个的（如几名职工），问过律师，用 case_overview 的 decide 给 several，再写'}`);
    // 前面的文书用的是另一个值，两边都有原文：交律师定。律师自己说的不和律所信息比
    else if (!(old.source === FIRM_SOURCE && lawyerSaid(now)) && !old.unsure && (old.settled || Object.hasOwn(FACTS, name)) && ![...passed, ...(now.others ?? [])].some((o) => same(o.value, old.value))) {
      (now.others ??= []).push({ value: old.value, source: old.source, ...(old.quote && { quote: old.quote }) });
    }
  }
  return { entries: [...entries.values()], auto, passed };
}
// 重出以前，把律师在这份 Word 里改的、去黄认可的，并进它的依据。
function reviewed(c, n) {
  return (n.used ?? []).map((e) => {
    const now = carried({ ...c, decided: [], modules: [{ nodes: [{ ...n, used: [e] }] }] }, e.name);
    const { name, value, quote } = now;
    if (!same(value, e.value)) return { name, value, source: '律师在 Word 里改的', quote, ...(now.others && { was: now.others }) };
    return now.settled ? { name, value, source: '律师在 Word 里去黄认可的', quote: value } : e;
  });
}

// 照律师定的改一份已出的 Word，change 回改没改。程序改的不算律师动过的。写不进去的，回为什么。
function amend(c, m, n, change) {
  const path = join(c.folder, ...n.file.split('/'));
  const buf = readFileSync(path);
  const doc = openDocx(buf);
  const old = rows(doc);
  if (!change(doc)) return {};
  const wrote = writtenOf(c.folder, n.file);
  const mine = n.hash === sum(buf);
  try {
    put(c, m, n, path, doc, n.on);
  } catch (x) {
    return { said: x.message };
  }
  const now = rows(doc);
  if (wrote) keepWritten(c.folder, n.file, wrote.map((line) => (old.includes(line) ? now[old.indexOf(line)] : line)));
  if (!mine) delete n.hash;
  return { done: true, said: `《${n.title}》已改好` };
}
const usesOf = (c, name) => docsOf(c).flatMap(({ m, n }) => (n.used ?? []).filter((e) => e.name === name).map((e) => ({ m, n, e })));
// 律师说这几个都对：各记一条，去黄，字不动。以前定成一个的，不再作准。
function allRight(c, name) {
  if (only(name)) throw new Error(`「${name}」只能有一个，请律师定以哪个为准`);
  const wrong = c.decided.some((d) => d.name === name);
  c.decided = c.decided.filter((d) => d.name !== name);
  return usesOf(c, name).flatMap(({ m, n, e }) => {
    if (!e.others?.length) return wrong && lawyerSaid(e) ? [`《${n.title}》以前改成了「${e.value}」一个，要照材料改回来，改以前的在「文书/旧版」里`] : [];
    const all = [e, ...e.others].map(({ value, source, quote }) => ({ name, value, source, quote }));
    const values = all.map((x) => x.value).sort((a, b) => b.length - a.length);
    const { done, said } = amend(c, m, n, (doc) => values.filter((v) => settle(doc, [v], v, spans)).length);
    if (done || !said) n.used.splice(n.used.indexOf(e), 1, ...all);
    return said ? [said] : [];
  });
}
// 律师定的，直接作准：记下来，还黄着的那几份 Word 由程序改好，不用再请模型。回每份的结果。
export function decide(c, items) {
  const said = [];
  const firm = firmFacts();
  for (const item of items) {
    const [name, value] = [item?.name, item?.value].map(nfc);
    if (name && item.several) {
      said.push(...allRight(c, name));
      continue;
    }
    if (!name || !value) throw new Error('decide 每条都要有 name 和 value');
    const used = usesOf(c, name);
    // 本来就有几个的，拿一个去换，会把别的都盖掉
    const many = new Set(used.filter(({ n, e }) => times(n.used, name) > 1 || plenty(rowsOf(c.folder, n.file), labelsOf(c.folder, n.file), e, n.used)?.clear).map(({ n }) => n));
    const one = !FACTS[name] && used.find(({ n, e }) => many.has(n) && [e, ...(e.others ?? [])].some((o) => same(o.value, value)));
    if (one) throw new Error(`《${one.n.title}》里「${name}」本来就有几个，「${value}」只是其中一个，没有定成它。律师要去掉或改哪一个，直接改那份文书`);
    // 认不准的，几个又都写着：真的只该有一个，要律师再说一遍
    const rest = item.only ? null : used.find(({ n, e }) => plenty(rowsOf(c.folder, n.file), labelsOf(c.folder, n.file), e, n.used));
    if (rest) throw new Error(`《${rest.n.title}》里「${name}」写着几个：${sayings([rest.e, ...rest.e.others])}。定成「${value}」，另外几个也会改成它，所以还没有定。先问律师：本来就有几个的给 several，真的只该有一个的给 only`);
    // 页眉上留着律所名占位的，还没用过这一项也要填
    const uses = FIRM_FACTS.includes(name) ? docsOf(c).flatMap(({ m, n }) => (!n.used ? [] : times(n.used, name) ? used.filter((x) => x.n === n) : [{ m, n, e: { name, value: '' } }])) : used;
    const before = c.decided.find((d) => d.name === name);
    const olds = [...(before ? [before.value, ...before.was] : []), ...uses.flatMap(({ e }) => [e.value, ...(e.others ?? []).map((o) => o.value)]),
      ...(c.removed ?? []).flatMap((x) => (x.node.used ?? []).filter((e) => e.name === name).map((e) => e.value))]; // 已移除的不改，恢复以后看得出还是旧的
    c.decided = [...c.decided.filter((d) => d !== before), { name, value, on: today(), ...(firm[name] && same(firm[name], value) && { firm: true }), was: [...new Set(olds)].filter((v) => v && !same(v, value)) }];
    for (const { m, n, e } of uses.filter((x) => !many.has(x.n))) {
      const { done, said: how } = amend(c, m, n, (doc) => settle(doc, [e.value, ...(e.others ?? []).map((o) => o.value), ...(FIRM_FACTS.includes(name) ? [FIRM] : [])], value, spans));
      if (done) n.used[e.value ? n.used.indexOf(e) : n.used.length] = { name, value, source: `律师 ${today()}`, quote: value };
      if (how) said.push(how);
    }
  }
  return said;
}
// 0.5.0 以前，几名职工这样本来就有几个的也会让律师选一个，选了就都改成那一个。连写两遍同一个值的看得出来；别的文书也照它改过的，一起提醒。
const merged = (c, n) => (n.used ?? []).filter((e) => /^律师 \d/.test(e.source) && !only(e.name) && usesOf(c, e.name).some((x) => {
  const v = norm(e.value);
  return same(x.e.value, v) && ['、', ',', '和', '及', '与'].some((gap) => norm(rowsOf(c.folder, x.n.file).join('\n')).includes(v + gap + v));
})).map((e) => `${e.name}：「${e.value}」可能盖掉了别的几个，照材料核对、改回来，改以前的在「文书/旧版」里`);
// 律师定了新说法，这份文书里还是旧的，或还标着黄。
export function due(c, n) {
  if (n.state === 'todo' || !n.used) return [];
  const text = norm(rowsOf(c.folder, n.file).join('\n'));
  // 改过律所信息，律师在 Word 里去黄认可了新的
  const firm = Object.keys(firmFacts()).filter((name) => !c.decided.some((d) => d.name === name)).flatMap((name) => {
    const now = carried(c, name);
    const old = now?.firm && n.used.find((e) => e.name === name && !open(e) && !same(e.value, now.value) && has(text, e.value));
    return old ? [`${name}由「${old.value}」改成「${now.value}」`] : [];
  });
  return [...merged(c, n), ...peopleDue(c, n, text), ...firm, ...c.decided.filter((d) => n.used.some((e) => e.name === d.name)).flatMap(({ name, value, was }) => {
    const now = norm(value);
    // 以前把几个当成一处几种说法定了一个，文书里几个都还在：别照着改
    if (was.length && plenty(rowsOf(c.folder, n.file), labelsOf(c.folder, n.file), { name, value, others: was.map((w) => ({ value: w })) }, n.used)?.chain) return [`${name}：里面写着几个，以前定成了「${value}」一个。本来就有几个的，文书不用改，在对话里说一声「${name}这几个都对」`];
    const old = was.filter((w) => !c.decided.some((d) => same(d.value, w)) && !n.used.some((e) => e.name !== name && same(e.value, w)) && has(text.replaceAll(now, '\n'), w));
    if (old.length) return [`${name}由「${old.join('」「')}」改成「${value}」`];
    return n.yellow.some((y) => norm(y.text) === now) ? [`${name}「${value}」已定，去掉黄色`] : [];
  })];
}

// ---- 总览：换个对话，读这一段就能接手 ----

// 写完时没标黄、要律师看一眼的话。律师自己存过这份以后不再提。
export const confirmOf = (c, n) => {
  const path = n.file && !n.from && n.state !== 'todo' && join(c.folder, ...n.file.split('/'));
  return path && fixedOf(n) && sum(readFileSync(path)) === n.hash ? fixedOf(n).confirm : '';
};
export function overview(c, line) {
  const written = c.modules.flatMap((m) => m.nodes.filter((n) => n.file && n.state !== 'todo'));
  const done = c.modules.flatMap((m) => m.nodes.filter((n) => n.elsewhere));
  const lost = c.modules.flatMap((m) => m.nodes.filter((n) => n.file && n.state === 'todo'));
  const undecided = written.flatMap((n) => asks(c, n).map((a) => `- 《${n.title}》${a.name}：${sayings(a.options)}${a.several ? '；也可能都对，不止一个' : ''}`));
  const behind = written.flatMap((n) => due(c, n).map((d) => `- 《${n.title}》：${d}`));
  const confirms = written.map((n) => [n, confirmOf(c, n)]).filter(([, x]) => x).map(([n, x]) => `- 《${n.title}》：${x}`);
  const always = offers(c);
  let room = 60; // 标黄项太多时只列前面的
  return [
    line,
    where(c) && `文件夹：${where(c)}`,
    written.length && `已出的文书（律师要看，在面板上点「打开」或用 open_document；不要复制到别处，改了副本案件里不会变）：\n${written.map((n) => {
      const some = n.yellow.slice(0, Math.min(20, Math.max(0, room)));
      room -= some.length;
      return `- 《${n.title}》${n.state === 'done' ? '完成' : `标黄 ${n.yellow.length} 处`}${n.from ? '，律师办好后导入的' : ''}｜${n.file}${some.map((y) => `\n  · ${y.near}`).join('')}${some.length < n.yellow.length ? '\n  · ……' : ''}`;
    }).join('\n')}`,
    confirms.length && `要请律师确认的（没有标黄，刚写好的要把原话告诉律师）：\n${confirms.join('\n')}`,
    lost.length && `出过但文件不见了，按没出算：${lost.map((n) => `《${n.title}》`).join('')}`,
    done.length && `律师说在别处办好了、没有文件的：${done.map((n) => `《${n.title}》`).join('')}`,
    c.removed && `从图上移除的（不当依据，律师要就用 edit_node 恢复）：${c.removed.map(({ module, node }) => `《${node.title}》（原在「${module}」${node.file ? `，${node.file}` : ''}）`).join('')}`,
    pendingText(c),
    hintText(hints(c)),
    behind.length && `律师定了、文书还没跟着改的（请律师在面板上点「更新」，或派子 agent 改）：\n${behind.join('\n')}`,
    undecided.length && `等律师定的（定了用 decide 记，程序会改好 Word；说都对的，decide 给 several）：\n${undecided.join('\n')}`,
    c.decided.length && `律师定过的：\n${c.decided.map((d) => `- ${d.name}：${d.value}（律师 ${d.on}）${d.was.length ? `；没采用：「${d.was.join('」「')}」` : ''}`).join('\n')}`,
    peopleLines(c).length && `本案的人（改用 people 重记）：\n${peopleLines(c).join('\n')}`,
    always.length && `律所信息里还空着、律师在本案补过的，问律师以后的案件都用这个吗，答了用 always 记：\n${always.map((x) => `- ${x.item}：${x.value}`).join('\n')}`,
    c.notes.length && `律师交代过的：\n${c.notes.map((n) => `- ${n}`).join('\n')}`,
  ].filter(Boolean).join('\n');
}
export const addNote = (c, note) => { c.notes.push(`${today()} ${nfc(note)}`); };
export function dropNote(c, words) {
  const hits = c.notes.filter((n) => n.includes(nfc(words)));
  if (!nfc(words) || hits.length !== 1) throw new Error(`要正好对上一条要求，现在对上 ${hits.length} 条`);
  c.notes = c.notes.filter((n) => n !== hits[0]);
}

// ---- 备料 ----

// 取料时用哪份底稿：点名的，或这个节点用的那份。
function paperOf(c, node, asked) {
  if (!asked) return templateOf(c, node);
  const path = caseFile(c, asked);
  const hit = templatesIn(c).find((f) => f.path === path);
  if (!hit) throw new Error('template 要是案件「模板」里的 .docx');
  return hit;
}

const RULES = `- 没有依据的不填，不推测。依据只有三种：案件里的材料、律师的话、已出的文书里没有黄色的内容。中途不提问。
- 「已核对」的直接用，不用重查，也不用再交。其余的用 read_file 的 find 一次查几种说法，会连同扫描件和前面的文书一起搜；只打开搜到的那几页。
- 新查到的值写进 values：value 照正文里的写法，只写值本身，不写整段话；quote 从文件里一字不差抄一句，要包含这个值；source 写文件路径加页码。工具会回原件核对，对不上的标黄。
- 出处优先写原始材料。前面的文书只在材料里没有时才用（如核查后的合计、律师补的内容）。
- 查到的说法不一致时，每种各写一条，name 相同，最可靠的写在前面，正文用它。法院文书和其他材料不一致的，用法院文书，另外的那条写 yields；其余的由律师定，工具会标黄。名单不算不一致，一项一条。「已核对」里写着「律所信息」的，材料里另有写法时，用一样的名称照样交上来，由律师定。
- 数字、合计只能查到一部分的（如只见3名职工欠薪，或申报期未满），不要空着：照查到的写，句中写明「按现有材料」，标 highlight，并在结果里提一句。
- 要用的信息每项都要交代：写进 values，或写进 missing（查过哪些说法、或为什么不适用）。
- draft 的每段正文、edits 里写进新内容的 insert 和 replace，都写 basis。自己拟的内容（制度、方案、计划里的具体做法和通行条款）可以写，但不写 basis，工具会整段标黄；手册只要求「要有某项制度」的，不算其中具体规定的依据。
- 期限照原文写（如「自收到决定书之日起30日内」），不推算到期日；从今天看已经过了的，在结果里提醒。法律规定可以引用，写明条文，拿不准的写 highlight。
- 日期写成「2026年9月12日」。案号分成几个占位的，拼起来要和原文一字不差。
- 模板原文像是写错了的（如法律名称），不改，在结果里提一句。`;
const FRESH = `${RULES}
- 逐段看清单：⟦1 …⟧ 是占位，用 fill；空格子直接 fill 段号。没写的占位和空格子由工具标黄；本来就该空着的格子、交出去以后由别人手写的横线和日期，写 leave。
- 「（债务人名称）」「（如有）」这类给填表人看的提示、几选一的写法，用 replace 去掉或选定（old 照清单上的原文，避开已经用 fill 的占位）；整段不适用的和 [说明] 段用 delete。其余原句不改不添。
- [页眉][页脚] 和落款也要核对：模板里留着的别的律所、别的案件的名称、地址、电话，用 replace 换成本案的，没有依据的整段 delete；已经是本案管理人的不动。
- 模板说某件事已经做过、情况属实（已通知、已告知、无异议等），找不到依据的，把那句 highlight。`;
const AGAIN = `${RULES}
- 只改黄色处 ⟪…⟫ 和律师点名的地方；点名的要在改动里写 asked；刚写完自己发现写错的，asked 写「自查：错在哪」，律师还没动过才行。其余是律师看过或改过的，不碰。
- 标着「律师填过」的黄色处，字不动，只写 unhighlight。
- 现在有依据的填上（填了就不黄）；仍没有的不用写，照样留黄。`;
const DRAFT = `${RULES}
- 没有空白模板，用 draft 从头写：标题、称谓（如「某某人民法院：」）、正文、落款和日期，一段一条。写成能直接用的文书，不写给律师看的说明。
- 照这类文书的通行写法，先把有关材料读够再写。缺的写成【…】占位，会标黄；没把握的字（上面说要写 highlight 的）用 ⟪…⟫ 包起来。
- 案件「指引」里有相关要求的，照着写。`;

export async function brief(c, m, node, { template: asked, page, rewrite }) {
  const anew = rewrite && node.state !== 'todo';
  if (anew && asked) throw new Error('重写用的是这份文书现在的模板。律师要用另一份，先用 template 换上');
  const template = asked;
  if (node.maybe) return `《${node.title}》可能已经办好了，先不写，也不要自己确认。请律师在面板上点一下，或直接回答是不是：\n${maybeText(node)}`;
  if (node.elsewhere) throw new Error(`律师说《${node.title}》在别处办好了，没有文件。要由工作台写，先用 edit_node 改回未出`);
  if (node.state !== 'todo' && !node.file.endsWith('.docx')) throw new Error(`《${node.title}》是导入的成品 ${node.file}，不是 .docx，改不了。要改，请律师给 Word 版；要重新写，先用 edit_node 改回未出`);
  if (anew && node.from) throw new Error(`《${node.title}》是导入的成品，不是工作台写的。要用模板重新写，先用 edit_node 改回未出`);
  const asking = askPeople(c);
  if (asking.before(node)) return `《${node.title}》要写到人，先不写，也不要自己定。请律师在面板上勾选，或直接回答：本案沿用这几位吗？\n${asking.groups.map((x) => `- ${x.item}：${peopleText(x.people)}`).join('\n')}\n答了用 case_overview 的 people 记（上面列的几项都写，不用谁就不写谁，一位都不用写空名单），只问这一次。记好再调 next_step。`;
  const known = docOf(node);
  let own = false; // 用的是不是律师自己的模板
  let base;
  let head;
  let list;
  let rules;
  if (node.state !== 'todo' && !anew) {
    const buf = readFileSync(join(c.folder, ...node.file.split('/')));
    const doc = openDocx(buf);
    const marks = (writtenOf(c.folder, node.file) ?? []).flatMap((row) => [...row.matchAll(/⟪([^⟫]*)⟫/g)].map((x) => x[1]));
    const touched = node.yellow.filter(({ text }) => {
      const i = marks.indexOf(text);
      if (i >= 0) marks.splice(i, 1);
      return i < 0;
    });
    [base, rules, list] = [`文书|${sum(buf)}`, AGAIN, listing(doc)];
    const late = due(c, node);
    head = `改已出的文书 ${node.file}，黄色 ${node.yellow.length} 处。${late.length ? `\n律师新定的，要跟着改（asked 写这里的原话）：\n${late.map((x) => `- ${x}`).join('\n')}` : ''}${touched.length ? `\n律师填过、还没去黄的：\n${touched.map((y) => `- ${y.text}（${y.near}）`).join('\n')}` : ''}`;
  } else {
    if (!anew) guard(m, node);
    const t = paperOf(c, node, template);
    const { lost } = template ? {} : templateFor(c, node);
    const from = !template && c.source ? flowOf(c) : null;
    if (t) {
      const buf = readFileSync(t.path);
      own = !isBuiltin(t.name);
      let doc;
      try {
        doc = scrub(openDocx(buf));
      } catch (e) {
        throw new Error(`《${node.title}》的模板「${basename(t.name)}」打不开：${e.message}。请律师在 Word 里打开看看，或换一份`);
      }
      [base, rules, list] = [`${t.name}|${sum(buf)}${template ? '|点名' : ''}`, FRESH, listing(doc)];
      // 律师自己的模板随时可能在 Word 里改过，每次用以前都重新认
      head = `用空白模板 ${shownName(t.name)}。${own && !countBlanks(doc) ? '没认出要填的空，这可能不是空白模板，告诉律师一句。' : ''}`;
    } else {
      [base, rules, list] = ['起草|', DRAFT, null];
      head = '没有找到对应的空白模板。下面「模板」里如果有合用的，带 template 再调一次；没有就从头起草。';
    }
    if (lost) head = `原来用的模板「${lost}」找不到了，告诉律师一句。${head}`;
    if (from?.broken) head = `律师给自带图配的模板读不出来，先用自带的，告诉律师一句。${head}`;
    if (from === undefined) head = `来源「${c.source.name}」找不到了，或读不出来，那里的模板用不上，告诉律师一句。${head}`;
  }
  if (anew) [base, head] = [`${base}|重写`, `用新模板重写已出的 ${node.file}，旧的会收进「文书/旧版」。${head}`];
  const ready = [];
  const wanting = [];
  const others = docsOf(c).filter(({ n }) => n !== node);
  const people = peopleIn(c, needed(node));
  ready.push(...people.map(entryLine));
  for (const name of alsoFirm(node)) {
    if (people.some((e) => e.name === name)) continue;
    if (listed(c, name)) {
      const seen = [...new Set(others.flatMap(({ n }) => (n.used ?? []).filter((e) => e.name === name && !open(e)).map((e) => e.value)))];
      if (seen.length || known.facts) wanting.push(`- ${name}：${FACTS[name].hint}（不止一项，照原件逐个核对，一项写一条 values，name 相同）${seen.length ? `【前面的文书记过：${seen.join('、')}。可能不全】` : ''}`);
      continue;
    }
    const old = withFirm(c, name, node, (x) => courtSays(c, x));
    const e = old && (open(old) ? old : await check(c, old));
    if (e && !e.unsure) ready.push(`${entryLine(e)}${e.others?.length ? `【另有：${sayings(e.others)}。先用前一个，工具会标黄请律师定】` : ''}`);
    else if (FACTS[name] && (e || known.facts || (!list && FIRM_FACTS.includes(name)))) {
      const { hint } = FACTS[name];
      wanting.push(`- ${name}：${hint}${e ? `【原来写「${e.value}」（${e.source}），没核对上：${e.why ?? '等律师对照原件'}。重新找】` : ''}`);
    }
  }
  // 律师在前面文书里动过的，不含还黄着的字；太多时只列前面的，其余搜得到
  const touched = others.flatMap(({ n }) => lawyerRows(c, n).map((row) => `- ${n.file}｜${row}`));
  const now = inside(node.file ? rowsOf(c.folder, node.file) : []);
  const old = anew || node.filled ? [
    ...reviewed(c, node).filter((e) => anew || !now.entry(e)).map(entryLine),
    ...(anew ? lawyerRows(c, node).map((row) => `- 律师补的、改的：${row}`) : []),
    ...(anew ? filledIn(c, node).filter((x) => x.yellow || node.filled?.includes(x)) : node.filled.filter((x) => !now.bit(x))).map((x) => `- ${x.yellow ? '律师填过、还没去黄的（写进去照样标黄）' : '律师补的、改的'}：${bitLine(x)}`),
  ] : [];
  const newer = new Set(newerFiles(c));
  const nodes = c.modules.flatMap((x) => x.nodes);
  const skipped = node.state === 'todo' ? nodes.slice(0, nodes.indexOf(node)).filter((n) => n.state === 'todo' && !n.skip && !n.conditional && !(n.choice && nodes.some((x) => x.choice === n.choice && (x === node || x.state !== 'todo')))) : [];
  return paged([
    `《${node.title}》（案件「${c.name}」，阶段「${m.title}」）`,
    `base: ${base}`,
    head,
    garbled(c) && `${garbledText(c)}，再调一次 next_step`,
    unsorted(c, '拿得准的先用 import_files 分好（是图上某一份成品的，带上 node），再调一次 next_step；拿不准的不管，在结果里提一句'),
    `今天是 ${today()}，只用来判断事情先后，不写进文书。`,
    skipped.length && `前面还没出的：${skipped.slice(0, 10).map((n) => `《${n.title}》`).join('')}${skipped.length > 10 ? ` 等 ${skipped.length} 份` : ''}。律师点名先出这份，照样写；这份正好要用到其中哪份的内容时，在结果里提醒一句缺什么。`,
    node.state === 'todo' && hintText(hints(c, node)),
    node.deadline && `期限原文（不用算日期）：${node.deadline}`,
    `\n# 规矩\n${rules}`,
    fixedOf(node) && `\n# 这份的固定内容，律师同意不标黄（和上面不一致的，照这里）\n- ${fixedOf(node).rule}。${node.state === 'todo' ? '' : '\n- 以前标黄的这类内容，写 unhighlight。'}`,
    c.notes.length && `\n# 律师交代过的\n${c.notes.map((n) => `- ${n}`).join('\n')}`,
    ready.length && `\n# 已核对，直接用\n${ready.join('\n')}`,
    old.length && `\n# ${anew ? '旧那份里的' : '换模板以前那份里有、还没带进来的'}，用得上的都带过来（照样作数，不用再交 values；律师改过的照律师的）。新模板里没有地方放的，在结果里列出来\n${old.join('\n')}`,
    wanting.length && `\n# 这份通常还要用到，到哪里找${own ? '（供参考，要填哪些以模板里的空为准，用不上的不用交代）' : ''}\n${wanting.join('\n')}`,
    touched.length && `\n# 律师在前面的文书里补的、改的（可以当依据，source 写那份文书）\n${touched.slice(0, 40).join('\n')}${touched.length > 40 ? '\n- ……其余用 find 搜' : ''}`,
    `\n# 案件里的文件\n${allFiles(c).map((f) => `- ${f.name}${newer.has(f.name) ? '【上次写文书以后新加的，先看有没有新说法】' : f.kind === DOCS ? '【律师办好的定稿】' : ''}`).join('\n') || '还没有'}`,
    others.length && `\n# 已出的文书\n${others.map(({ n }) => `- ${n.file}${n.from && n.state === 'done' ? '【律师办好的定稿】' : ''}`).join('\n')}`,
    list && `\n# 清单\n${list}`,
  ].filter(Boolean).join('\n'), page);
}

// ---- 写出 ----

// 存成 Word：Word 开着时不写，上一版收进旧版，写出的样子另留一份。
function put(c, m, node, path, doc, on = new Date().toISOString()) {
  const lock = wordLock(path);
  const inUse = lock ? `《${node.title}》正在 Word 里开着，没有写。请律师存盘并关掉 Word，再来一次；已经关了的话，删掉文书旁边的这个文件：${basename(lock)}`
    : `《${node.title}》的文件正被占用，没有写。多半是正在 Word 里开着，请律师存盘并关掉 Word，再来一次；没开 Word 的话，可能是同步或杀毒软件占着，稍等再来`;
  if (existsSync(path) && lock) throw new Error(inUse);
  const out = saveDocx(doc);
  try {
    replaceDoc(c, m, node, path, out);
  } catch (e) {
    throw ['EPERM', 'EACCES', 'EBUSY'].includes(e.code) ? new Error(inUse) : e;
  }
  node.hash = sum(out);
  node.on = on;
}

// 模板里留着的别家律所、旧案的字，标黄。正文只认律所名；页眉页脚里还认公司、法院、案号，
// 写着别家律所的整段标，没写本所的连地址、电话也标。
function strangers(doc, firm, known) {
  const values = known.split('\n').filter((v) => v.length > 1).sort((a, b) => b.length - a.length);
  const left = (text) => values.reduce((t, v) => t.replaceAll(v, '\n'), norm(text));
  const others = (text, kinds) => named(left(text), kinds).map((x) => x.replace(/^[()]+/, '')).filter((x) => !values.some((v) => v.endsWith(x)));
  const margins = rows(doc).filter((row) => /^页[眉脚]：/.test(row)).map((row) => row.slice(3));
  const alien = margins.some((x) => others(x, FIRMS).length);
  const ours = !!firm && margins.some((x) => has(norm(x), firm));
  return suspect(doc, (text, margin) => {
    if (!margin) return others(text, FIRMS);
    const contact = /\d{7,}|\d{3,4}-\d{7,8}|[路街道巷]\d+号|law|attorney|律师/i.test(norm(text));
    if (alien || (!ours && contact)) return [text];
    return [...others(text, `${FIRMS}|公司|法院`), ...[...text.matchAll(DATA)].map(([x]) => x).filter((x) => !(ours && /^\d+$/.test(x)) && !has(known, x))];
  }, spans);
}

const NUMBERS = new RegExp(`\\d{3,4}-\\d{7,8}|${DATA.source}`, 'g');
// 改或重写已出的：律师在旧那份里改过的说法优先，别处带来的不盖掉它；这次交的和它不一样，交律师定。
function preferOld(c, node, { entries, auto }) {
  const old = reviewed(c, node).filter((e) => !listed(c, e.name) && times(entries, e.name) < 2);
  const other = (x) => old.find((e) => e.name === x.name && !same(e.value, x.value));
  const fixed = (e) => e?.source.startsWith('律师');
  return {
    entries: entries.map((x) => (fixed(other(x)) && !lawyerSaid(x) ? { ...x, others: [...(x.others ?? []), other(x)] } : x)),
    auto: auto.filter((x) => !other(x) || lawyerSaid(x) || (x.settled && !fixed(other(x)))),
  };
}
const numbers = (text) => text.match(NUMBERS) ?? [];
const bitLine = ({ text, label }) => `${label ? `${label}：` : ''}${text}`;
// 律师到现在为止在这份文书里补的、改的字，换模板以前的也算。
const filledIn = (c, node) => [...(node.filled ?? []), ...lawyerBits(c, node).filter((x) => !node.filled?.some((y) => y.text === x.text))];
// 值在一份依据里分几段写的，有一段在就算在。
const parts = (e) => e.value.split(/[、；;]/).filter(Boolean);
// 这份 Word（lines）里有没有那条依据、律师补的那几个字。「联系电话 0571…」这样的，号码在就算。
function inside(lines) {
  const text = norm(lines.join('\n'));
  return {
    entry: (e) => parts(e).every((v) => has(text, v)),
    bit: (x) => has(text, norm(x.text)) || (numbers(x.text).length && x.text.replace(NUMBERS, '').length <= 8 && numbers(x.text).every((v) => has(text, norm(v)))),
  };
}

// more：几个都写着、认不准是不是都对的，后面那几个。写到哪里同样黄到哪里，但不算没有依据。
export function writeDocument(c, m, node, args, { entries, auto, passed, more }) {
  const { base, edits, draft, missing = [] } = args;
  const [kind, hash, how] = String(base ?? '').split('|'); // 见 brief
  const [named, anew] = [how === '点名', how === '重写'];
  const target = node.state === 'todo' ? fileFor(c, m, node, '.docx') : node.file;
  const path = join(c.folder, ...target.split('/'));
  const again = kind === '文书';
  if (!hash && kind !== '起草') throw new Error('base 照 next_step 给的原样写');
  if ((again || anew) !== (node.state !== 'todo')) throw new Error('这份文书已经写出过，或刚被改回未出，请重新调 next_step 再写');
  if (again || anew) ({ entries, auto } = preferOld(c, node, { entries, auto }));
  const many = (name) => listed(c, name) || times(entries, name) > 1;
  const mine = again || anew ? reviewed(c, node).filter((e) => ![...entries, ...auto].some((x) => x.name === e.name && (!many(e.name) || same(x.value, e.value)))) : [];
  // 律师补的、改的：旧那份的依据里没有的那些
  const had = anew ? reviewed(c, node) : [];
  const bits = (anew ? filledIn(c, node) : node.filled ?? []).filter((x) => !mine.some((e) => norm(e.value).includes(norm(x.text))));
  const settledBits = bits.filter((x) => !x.yellow).map((x) => x.text);
  if (!again) {
    if (!anew) guard(m, node);
    // 律师自己的模板，要填哪些以模板里的空为准
    const told = [...entries, ...auto, ...mine, ...missing].map((x) => x?.name);
    const silent = (isBuiltin(kind) || kind === '起草' ? docOf(node).facts ?? [] : []).filter((name) => !told.includes(name));
    if (silent.length) throw new Error(`这几项没有交代：${silent.join('、')}。找到的写进 values，查过没有的、不适用的写进 missing`);
  }

  const all = [...entries, ...auto, ...mine];
  const proof = [...all, ...(more ?? [])];
  const known = [...proof.map((e) => e.value), ...c.decided.map((d) => d.value), ...c.notes, ...settledBits].map(norm).join('\n');
  const quotes = norm(proof.filter((e) => !e.unsure).map((e) => `${e.value}\n${e.quote ?? ''}`).join('\n'));
  // 没核对上的、说法不一致的，写到哪里黄到哪里；太短的数字到处都有，只认整格
  const doubted = [...entries, ...auto, ...(again || anew ? mine.filter((e) => waiting(c, node).some((w) => w.name === e.name)) : [])].filter(open).concat(more ?? []).flatMap(parts);
  // 去掉有依据的值以后还剩下的字
  const values = [...proof.flatMap((e) => [e.value, ...parts(e)]), ...settledBits.filter((x) => x.length > 1), ...settledBits.flatMap(numbers)].map(norm).sort((a, b) => b.length - a.length);
  const rest = (text) => values.reduce((t, v) => t.replaceAll(v, '\n'), norm(text));
  // 没有依据的日期、案号、金额、号码，由程序标黄，不靠模型自觉。
  const flagged = new Set();
  const doubt = (text, asked = '', whole = false) => {
    // 表头写着单位的，交来的只有数
    const sum = (v) => /^[\d,.]+元$/.test(v) && proof.some((e) => !tiny(e.value) && /[元款费薪资额价债金酬]/.test(e.name) && norm(e.value) === norm(v).slice(0, -1));
    const backed = (v) => has(known, v) || sum(v) || has(norm(asked), v); // 律师点名时说的话也是依据
    if ((whole && !backed(text) && /[\p{L}\p{N}]/u.test(rest(text))) || [...text.matchAll(DATA)].some(([x]) => !backed(x))) flagged.add(text);
    else if (!doubted.some((v) => tiny(v) && norm(v) === norm(text))) return false;
    return true;
  };
  // 自己拟的内容也算没有依据：新写的话要有 basis，而且里面真有那处查到的值；拿不出或对不上的整段标黄。limit 是不写依据也行的字数。
  const files = [...allFiles(c).map((f) => f.name), ...docsOf(c).map(({ n }) => n.file), FIRM_SOURCE].map(norm);
  let loose = 0;
  const fixed = fixedOf(node);
  // 通行做法里夹着的案件事实，一句一句看
  const alleged = (text) => { const x = rest(text); return factual(x) && !x.split(/[。;,:、\n]/).every((y) => !y || has(quotes, y)); };
  const invented = ({ text = '', old = '', asked = '', basis }, limit) => {
    const from = norm(basis);
    if (/^律师:|《[^》]+》第[^条]{1,12}条/.test(from) || proof.some((e) => !e.unsure && (from.includes(norm(e.name)) || files.some((f) => from.includes(f) && norm(e.source).includes(f))) && parts(e).some((v) => has(norm(text), v)))) return false;
    if (isPractice(fixed, basis) && !alleged(text)) return false;
    if (/^(特此|此致|附件|附:)/.test(norm(text)) && text.length <= 30) return false;
    const had = [old, asked].map(norm).join('\n');
    const fresh = rest(text.replace(/【[^】]*】|⟪[^⟫]*⟫/g, '')).split(/[。;,:、\n]/).filter((x) => x && !had.includes(x) && !has(quotes, x) && !isSystem(fixed, x)).join('');
    if (fresh.length <= limit) return false;
    loose++;
    return true;
  };
  const stale = []; // 律师自己的模板里原来就留着的别的案件的内容，写完还在的标黄
  let doc;
  if (kind === '起草') {
    if (!draft?.length || edits) throw new Error('没有空白模板，只交 draft');
    doc = openDocx(readFileSync(LAYOUT));
    compose(doc, draft.map((d) => ({
      ...d,
      text: typeof d?.text !== 'string' ? d?.text : invented(d, (d.style ?? '正文') === '正文' ? 0 : 20) ? `⟪${d.text.replace(/[⟪⟫]/g, '')}⟫` : d.text.split(/(⟪[^⟫]*⟫|【[^】]*】)/)
        .map((part, i) => (i % 2 ? part : part.replace(DATA, (v) => (doubt(v) ? `⟪${v}⟫` : v)))).join(''),
    })));
  } else {
    if (!edits?.length || draft) throw new Error('有底稿，只交 edits');
    const paper = again ? { path } : named ? paperOf(c, node, kind) : templateOf(c, node);
    const buf = (again || paper?.name === kind) && readFileSync(paper.path);
    if (!buf || sum(buf) !== hash) throw new Error('底稿变了（律师可能刚改过，或换了模板），请重新调 next_step 再写');
    doc = openDocx(buf);
    if (!again) scrub(doc);
    if (!again && !isBuiltin(kind)) stale.push(...foreignIn(doc, node, known.split('\n')));
    const untouched = node.hash === hash; // 上次写出后律师没动过
    const lines = rows(doc);
    const names = labels(doc);
    const plain = (e, text) => isRoster(fixed, rest(text)) || (isRoutine(fixed, e.basis, names[Number(/^p(\d+)/.exec(e.at)?.[1])] ?? '') && !alleged(text));
    const kept = (e) => e?.op !== 'highlight' || again || !isPromise(fixed, e.old ?? lines[Number(/^p(\d+)$/.exec(e.at)?.[1])] ?? '');
    applyEdits(doc, edits.filter(kept).map((e) => {
      if (!e || e.highlight) return e;
      const self = e.asked?.startsWith('自查');
      if (self && !untouched) e = { ...e, asked: undefined };
      const text = [e.text, ...(e.rows ?? []).flat()].filter((x) => typeof x === 'string').join('\n');
      const writes = text && ['fill', 'replace', 'insert', 'insert_row'].includes(e.op);
      const made = ['insert', 'replace'].includes(e.op) && text && invented(self ? { ...e, asked: '' } : e, e.op === 'insert' ? 0 : 3);
      return made || (writes && doubt(text, self ? '' : e.asked, e.op === 'fill' && !plain(e, text))) ? { ...e, highlight: true } : e;
    }), !again, isBuiltin(kind)); // 自带模板要填的都写着 XX
  }
  // 写进去才看得出本来就有几个的，拆开各记一条，从头再写一遍：刚才把后面几个当成没依据的了
  const several = more ? [] : entries.map((e) => [e, plenty(rows(doc), labels(doc), e, all)]).filter(([, x]) => x);
  if (several.length) {
    const others = (e) => e.others.map((o) => ({ name: e.name, ...o }));
    const clear = new Set(several.filter(([, x]) => x.clear).map(([e]) => e));
    return writeDocument(c, m, node, args, { entries: entries.flatMap((e) => (clear.has(e) ? [{ ...e, others: undefined }, ...others(e)] : [e])), auto, passed, more: several.filter(([e]) => !clear.has(e)).flatMap(([e]) => others(e)) });
  }
  paint(doc, doubted.filter((v) => !tiny(v)), spans);
  const fact = firmFact(node);
  const firm = all.find((e) => e.name === fact && !open(e))?.value;
  const before = [...(c.decided.find((d) => d.name === fact)?.was ?? []), ...(again ? node.used ?? [] : []).filter((e) => e.name === fact).map((e) => e.value)];
  letterhead(doc, firm, before.filter((v) => !same(v, firm)), spans);
  const foreign = again || kind === '起草' ? [] : strangers(doc, firm, known);
  // 页眉页脚的律所、公司、地址 strangers 已经看过；知道本所电话的，旧电话在这里补上
  const phones = firmFacts().律所电话 ? stale.filter((v) => /^[\d -]+$/.test(v)) : [];
  foreign.push(...new Set(suspect(doc, (row, margin) => (margin ? phones : stale), spans)));
  const pictures = again || kind === '起草' || isBuiltin(kind) ? [] : pictured(doc);

  const wrote = again ? node.wrote : writtenWith(c, node, hash);
  put(c, m, node, path, doc);
  if (!again) {
    Object.assign(node, { file: target, wrote });
    for (const key of ['from', 'maybe', 'elsewhere']) delete node[key];
  }
  keepWritten(c.folder, node.file, rows(doc));
  const written = norm(rows(doc).join('\n'));
  const here = (e) => parts(e).some((v) => has(written, v));
  const now = inside(rows(doc));
  const replaced = (e) => !many(e.name) && all.some((x) => x.name === e.name && !same(x.value, e.value) && here(x));
  const left = [...had.filter((e) => !now.entry(e) && !replaced(e)).map((e) => `${e.name}：${e.value}`), ...(anew ? bits.filter((x) => !now.bit(x)).map(bitLine) : [])];
  if (anew) node.filled = bits; // 没带进来的也留着，下次还带得出来
  node.used = [...entries, ...auto.filter(here), ...mine].map(({ why, settled, ...e }) => e);
  learn(c, node, [...node.used.filter((e) => !e.unsure).map((e) => e.source), ...[...(edits ?? []), ...(draft ?? [])].map((x) => x?.basis ?? '')]);
  delete node.skip;
  return { path: where(c, node.file), lost: left, flagged: [...flagged], foreign, pictures, loose, confirm: fixed?.confirm, doubtful: entries.filter((e) => e.unsure), passed, missing: again ? [] : missing, spoken: entries.filter((e) => norm(e.source).startsWith('律师:')) };
}

// ---- 打开 ----

// 用电脑默认的程序打开。路径不拼进命令，Windows 上经环境变量传。
export function openFile(path, shown) {
  if (process.env.LAWYERBENCH_OPENED) return appendFileSync(process.env.LAWYERBENCH_OPENED, `${path}\n`); // 测试用
  const [command, args, env] = {
    win32: [join(process.env.SystemRoot ?? 'C:\\Windows', 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe'),
      ['-NoProfile', '-NonInteractive', '-Command', '$ErrorActionPreference = "Stop"; Invoke-Item -LiteralPath $env:LAWYERBENCH_OPEN'], { LAWYERBENCH_OPEN: path }],
    darwin: ['/usr/bin/open', [path]],
  }[process.platform] ?? ['xdg-open', [path]];
  return new Promise((done, fail) => {
    const child = spawn(command, args, { stdio: 'ignore', windowsHide: true, env: { ...process.env, ...env } });
    const failed = (why) => fail(new Error(`没能打开（${why}）。请自己打开这个文件：${shown}`));
    child.once('error', (e) => failed(e.code));
    child.once('exit', (code) => (code ? failed(`代码 ${code}`) : done()));
  });
}
