// 出文书：给写文书的子 agent 备料，再把它写好的改动落成 Word。值从哪来、对不对，见 evidence.mjs。
import { spawn } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, dirname, join } from 'node:path';
import { FIRM, applyEdits, compose, letterhead, listing, openDocx, paint, pictured, rows, saveDocx, scrub, settle, suspect } from './docx.mjs';
import { allFiles, carried, changed, check, docsOf, filesIn, has, lawyerRows, newerFiles, norm, open, same, spans, waiting } from './evidence.mjs';
import { guard, hintText, hints, maybeText, pendingText } from './claims.mjs';
import { factual, fixedOf, isPractice, isPromise, isSystem } from './fixed.mjs';
import { fixPath } from './names.mjs';
import { filePages, paged } from './read.mjs';
import { DOCS, INBOX, KINDS, fileName, garbled, keepWritten, labelsOf, localText, moveInto, nfc, rowsOf, scanMode, shelve, stamp, where, writtenOf } from './store.mjs';

const builtin = JSON.parse(readFileSync(new URL('./documents.json', import.meta.url), 'utf8'));
const FIRM_FACT = '管理人机构';
const LAYOUT = new URL('./templates/律所默认版式.docx', import.meta.url);

const today = () => stamp().slice(0, 10);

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
export function caseFile(c, input) {
  const given = nfc(input).replaceAll('\\', '/');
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
export const asks = (c, n) => waiting(c, n).filter((e) => e.others?.length).map((e) => ({ name: e.name, options: [e, ...e.others].map(({ value, source }) => ({ value, source })) }));

// 一份文书通常要用到哪些。没有清单的，带上几乎每份都要写的。
const COMMON = ['债务人名称', '受理法院', '破产申请人', '受理破产申请日期', '受理裁定书案号', '案号', '指定管理人决定书案号', '管理人机构', '管理人负责人'];
const needed = (node) => builtin.documents[node.title]?.facts ?? COMMON;

// 名单类的一项一条，同名不算说法不一致，也不自动带到下一份：每份都要照原件补全。律师定过的除外。
const listed = (c, name) => !!builtin.facts[name]?.list && !c.decided.some((d) => d.name === name);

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
    } else (main.others ??= []).push({ value, source, ...(quote && { quote }) });
  }
  const auto = [];
  for (const name of new Set([...needed(node), ...entries.keys()])) {
    if (listed(c, name.split('|')[0])) continue;
    const before = carried(c, name, node);
    if (!before) continue;
    const old = open(before) ? before : await check(c, before);
    const now = entries.get(name);
    if (!now) {
      if (!old.unsure) auto.push(old);
    } else if (same(now.value, old.value)) {
      if (old.settled || (now.unsure && !old.unsure)) entries.set(name, old);
      else if (old.others) now.others = old.others;
    } else if (old.settled && old.source.startsWith('律师')) throw new Error(`「${name}」律师已定为「${old.value}」，照它写`);
    // 前面的文书用的是另一个值，两边都有原文：交律师定
    else if (!old.unsure && (old.settled || Object.hasOwn(builtin.facts, name)) && ![...passed, ...(now.others ?? [])].some((o) => same(o.value, old.value))) {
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

// 律师定的，直接作准：记下来，还黄着的那几份 Word 由程序改好，不用再请模型。回每份的结果。
export function decide(c, items) {
  const said = [];
  for (const item of items) {
    const [name, value] = [item?.name, item?.value].map(nfc);
    if (!name || !value) throw new Error('decide 每条都要有 name 和 value');
    // 页眉上留着律所名占位的，还没用过这一项也要填
    const uses = docsOf(c).flatMap(({ m, n }) => {
      const used = (n.used ?? []).filter((e) => e.name === name);
      return (used.length || name !== FIRM_FACT || !n.used ? used : [{ name, value: '' }]).map((e) => ({ m, n, e }));
    });
    const before = c.decided.find((d) => d.name === name);
    const olds = [...(before ? [before.value, ...before.was] : []), ...uses.flatMap(({ e }) => [e.value, ...(e.others ?? []).map((o) => o.value)])];
    c.decided = [...c.decided.filter((d) => d !== before), { name, value, on: today(), was: [...new Set(olds)].filter((v) => v && !same(v, value)) }];
    for (const { m, n, e } of uses) {
      const path = join(c.folder, ...n.file.split('/'));
      const buf = readFileSync(path);
      const doc = openDocx(buf);
      const old = rows(doc);
      if (!settle(doc, [e.value, ...(e.others ?? []).map((o) => o.value), ...(name === FIRM_FACT ? [FIRM] : [])], value, spans)) continue;
      const wrote = writtenOf(c.folder, n.file);
      const mine = n.hash === sum(buf);
      try {
        put(c, m, n, path, doc, n.on);
      } catch (x) {
        said.push(x.message);
        continue;
      }
      // 程序改的不算律师动过的
      const now = rows(doc);
      if (wrote) keepWritten(c.folder, n.file, wrote.map((line) => (old.includes(line) ? now[old.indexOf(line)] : line)));
      if (!mine) delete n.hash;
      n.used[e.value ? n.used.indexOf(e) : n.used.length] = { name, value, source: `律师 ${today()}`, quote: value };
      said.push(`《${n.title}》已改好`);
    }
  }
  return said;
}
// 律师定了新说法，这份文书里还是旧的，或还标着黄。
export function due(c, n) {
  if (n.state === 'todo' || !n.used) return [];
  const text = norm(rowsOf(c.folder, n.file).join('\n'));
  return c.decided.filter((d) => n.used.some((e) => e.name === d.name)).flatMap(({ name, value, was }) => {
    const now = norm(value);
    const old = was.filter((w) => !c.decided.some((d) => same(d.value, w)) && !n.used.some((e) => e.name !== name && same(e.value, w)) && has(text.replaceAll(now, '\n'), w));
    if (old.length) return [`${name}由「${old.join('」「')}」改成「${value}」`];
    return n.yellow.some((y) => norm(y.text) === now) ? [`${name}「${value}」已定，去掉黄色`] : [];
  });
}

// ---- 总览：换个对话，读这一段就能接手 ----

export function overview(c, line) {
  const written = c.modules.flatMap((m) => m.nodes.filter((n) => n.file && n.state !== 'todo'));
  const done = c.modules.flatMap((m) => m.nodes.filter((n) => n.elsewhere));
  const lost = c.modules.flatMap((m) => m.nodes.filter((n) => n.file && n.state === 'todo'));
  const undecided = written.flatMap((n) => asks(c, n).map((a) => `- 《${n.title}》${a.name}：${sayings(a.options)}`));
  const behind = written.flatMap((n) => due(c, n).map((d) => `- 《${n.title}》：${d}`));
  let room = 60; // 标黄项太多时只列前面的
  return [
    line,
    where(c) && `文件夹：${where(c)}`,
    written.length && `已出的文书（律师要看，在面板上点「打开」或用 open_document；不要复制到别处，改了副本案件里不会变）：\n${written.map((n) => {
      const some = n.yellow.slice(0, Math.min(20, Math.max(0, room)));
      room -= some.length;
      return `- 《${n.title}》${n.state === 'done' ? '完成' : `标黄 ${n.yellow.length} 处`}${n.from ? '，律师办好后导入的' : ''}｜${n.file}${some.map((y) => `\n  · ${y.near}`).join('')}${some.length < n.yellow.length ? '\n  · ……' : ''}`;
    }).join('\n')}`,
    lost.length && `出过但文件不见了，按没出算：${lost.map((n) => `《${n.title}》`).join('')}`,
    done.length && `律师说在别处办好了、没有文件的：${done.map((n) => `《${n.title}》`).join('')}`,
    pendingText(c),
    hintText(hints(c)),
    behind.length && `律师定了、文书还没跟着改的（请律师在面板上点「更新」，或派子 agent 改）：\n${behind.join('\n')}`,
    undecided.length && `等律师定的（定了用 decide 记，程序会改好 Word）：\n${undecided.join('\n')}`,
    c.decided.length && `律师定过的：\n${c.decided.map((d) => `- ${d.name}：${d.value}（律师 ${d.on}）${d.was.length ? `；没采用：「${d.was.join('」「')}」` : ''}`).join('\n')}`,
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

const sum = (buf) => createHash('sha256').update(buf).digest('hex').slice(0, 12);
// 用哪份空白模板：点名的、案件里同名的、自带的。
function templateOf(c, node, asked) {
  const own = allFiles(c).filter((f) => f.kind === '模板' && /\.docx$/i.test(f.name));
  if (asked) {
    const path = caseFile(c, asked);
    const hit = own.find((f) => f.path === path);
    if (!hit) throw new Error('template 要是案件「模板」里的 .docx');
    return hit;
  }
  const name = builtin.documents[node.title]?.template;
  const same = own.find((f) => basename(f.name) === name || nfc(basename(f.name)).replace(/\.docx$/i, '') === node.title);
  return same ?? (name ? { name: `自带/${name}`, path: new URL(`./templates/${encodeURIComponent(name)}`, import.meta.url) } : null);
}

const RULES = `- 没有依据的不填，不推测。依据只有三种：案件里的材料、律师的话、已出的文书里没有黄色的内容。中途不提问。
- 「已核对」的直接用，不用重查，也不用再交。其余的用 read_file 的 find 一次查几种说法，会连同扫描件和前面的文书一起搜；只打开搜到的那几页。
- 新查到的值写进 values：value 照正文里的写法，只写值本身，不写整段话；quote 从文件里一字不差抄一句，要包含这个值；source 写文件路径加页码。工具会回原件核对，对不上的标黄。
- 出处优先写原始材料。前面的文书只在材料里没有时才用（如核查后的合计、律师补的内容）。
- 查到的说法不一致时，每种各写一条，name 相同，最可靠的写在前面，正文用它。法院文书和其他材料不一致的，用法院文书，另外的那条写 yields；其余的由律师定，工具会标黄。名单不算不一致，一项一条。
- 数字、合计只能查到一部分的（如只见3名职工欠薪，或申报期未满），不要空着：照查到的写，句中写明「按现有材料」，标 highlight，并在结果里提一句。
- 要用的信息每项都要交代：写进 values，或写进 missing（查过哪些说法、或为什么不适用）。
- draft 的每段正文、edits 里写进新内容的 insert 和 replace，都写 basis。自己拟的内容（制度、方案、计划里的具体做法和通行条款）可以写，但不写 basis，工具会整段标黄；手册只要求「要有某项制度」的，不算其中具体规定的依据。
- 期限照原文写（如「自收到决定书之日起30日内」），不推算到期日；从今天看已经过了的，在结果里提醒。法律规定可以引用，写明条文，拿不准的写 highlight。
- 日期写成「2026年9月12日」。案号分成几个占位的，拼起来要和原文一字不差。
- 模板原文像是写错了的（如法律名称），不改，在结果里提一句。`;
const FRESH = `${RULES}
- 逐段看清单：⟦1 …⟧ 是占位，用 fill；空格子直接 fill 段号。没写的占位和空格子由工具标黄，本来就该空着的格子写 leave。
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

export async function brief(c, m, node, { template, page }) {
  if (node.maybe) return `《${node.title}》可能已经办好了，先不写，也不要自己确认。请律师在面板上点一下，或直接回答是不是：\n${maybeText(node)}`;
  if (node.elsewhere) throw new Error(`律师说《${node.title}》在别处办好了，没有文件。要由工作台写，先用 edit_node 改回未出`);
  if (node.state !== 'todo' && !node.file.endsWith('.docx')) throw new Error(`《${node.title}》是导入的成品 ${node.file}，不是 .docx，改不了。要改，请律师给 Word 版；要重新写，先用 edit_node 改回未出`);
  const known = builtin.documents[node.title] ?? {};
  let base;
  let head;
  let list;
  let rules;
  if (node.state !== 'todo') {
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
    guard(m, node);
    const t = templateOf(c, node, template);
    if (t) {
      const buf = readFileSync(t.path);
      [base, rules, list] = [`${t.name}|${sum(buf)}`, FRESH, listing(scrub(openDocx(buf)))];
      head = `用空白模板 ${t.name}。`;
    } else {
      [base, rules, list] = ['起草|', DRAFT, null];
      head = '没有找到对应的空白模板。下面「模板」里如果有合用的，带 template 再调一次；没有就从头起草。';
    }
  }
  const ready = [];
  const wanting = [];
  const others = docsOf(c).filter(({ n }) => n !== node);
  for (const name of needed(node)) {
    if (listed(c, name)) {
      const seen = [...new Set(others.flatMap(({ n }) => (n.used ?? []).filter((e) => e.name === name && !open(e)).map((e) => e.value)))];
      if (seen.length || known.facts) wanting.push(`- ${name}：${builtin.facts[name].hint}（不止一项，照原件逐个核对，一项写一条 values，name 相同）${seen.length ? `【前面的文书记过：${seen.join('、')}。可能不全】` : ''}`);
      continue;
    }
    const old = carried(c, name, node);
    const e = old && (open(old) ? old : await check(c, old));
    if (e && !e.unsure) ready.push(`${entryLine(e)}${e.others?.length ? `【另有：${sayings(e.others)}。先用前一个，工具会标黄请律师定】` : ''}`);
    else if (e || known.facts || (!list && name === '管理人机构')) {
      const { hint } = builtin.facts[name];
      wanting.push(`- ${name}：${hint}${e ? `【原来写「${e.value}」（${e.source}），没核对上：${e.why ?? '等律师对照原件'}。重新找】` : ''}`);
    }
  }
  // 律师在前面文书里动过的，不含还黄着的字；太多时只列前面的，其余搜得到
  const touched = others.flatMap(({ n }) => lawyerRows(c, n).map((row) => `- ${n.file}｜${row}`));
  const newer = new Set(newerFiles(c));
  const nodes = c.modules.flatMap((x) => x.nodes);
  const skipped = node.state === 'todo' ? nodes.slice(0, nodes.indexOf(node)).filter((n) => n.state === 'todo' && !n.skip && !n.conditional && !(n.choice && nodes.some((x) => x.choice === n.choice && (x === node || x.state !== 'todo')))) : [];
  return paged([
    `《${node.title}》（案件「${c.name}」，模块「${m.title}」）`,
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
    wanting.length && `\n# 这份通常还要用到，到哪里找\n${wanting.join('\n')}`,
    touched.length && `\n# 律师在前面的文书里补的、改的（可以当依据，source 写那份文书）\n${touched.slice(0, 40).join('\n')}${touched.length > 40 ? '\n- ……其余用 find 搜' : ''}`,
    `\n# 案件里的文件\n${allFiles(c).map((f) => `- ${f.name}${newer.has(f.name) ? '【上次写文书以后新加的，先看有没有新说法】' : f.kind === DOCS ? '【律师办好的定稿】' : ''}`).join('\n') || '还没有'}`,
    others.length && `\n# 已出的文书\n${others.map(({ n }) => `- ${n.file}${n.from && n.state === 'done' ? '【律师办好的定稿】' : ''}`).join('\n')}`,
    list && `\n# 清单\n${list}`,
  ].filter(Boolean).join('\n'), page);
}

// ---- 写出 ----

const DATA = /\d{2,4}年\d{1,2}月(?:\d{1,2}日)?|[（(]\d{4}[）)][^\s，。；、]{1,14}?号|\d[\d,]*(?:\.\d+)?万?元|\d{7,}/g;

// 存成 Word：Word 开着时不写，上一版收进旧版，写出的样子另留一份。
function put(c, m, node, path, doc, on = new Date().toISOString()) {
  // Word 开着时旁边有个 ~$ 开头的文件，名字长的会去掉开头一两个字
  const locks = [0, 1, 2].map((n) => join(dirname(path), `~$${basename(path).slice(n)}`));
  const lock = locks.find((x) => existsSync(x));
  const inUse = `《${node.title}》正在 Word 里开着，没有写。请律师存盘并关掉 Word，再来一次${lock ? `；已经关了的话，删掉文书旁边的这个文件：${basename(lock)}` : ''}`;
  if (existsSync(path) && lock) throw new Error(inUse);
  mkdirSync(dirname(path), { recursive: true });
  if (existsSync(path)) shelve(c, m, node, path);
  const tmp = join(dirname(path), `.${process.pid}.tmp`);
  const out = saveDocx(doc);
  writeFileSync(tmp, out);
  try {
    moveInto(tmp, path);
  } catch (e) {
    throw ['EPERM', 'EACCES', 'EBUSY'].includes(e.code) ? new Error(inUse) : e;
  }
  node.hash = sum(out);
  node.on = on;
}

// 模板里留着的别家律所、旧案的字，标黄。正文只认律所名；页眉页脚里还认公司、法院、案号，
// 写着别家律所的整段标，没写本所的连地址、电话也标。
const PLAIN_WORDS = /^.*(委托|聘请|选聘|聘任|指定|所在|所属|担任|接受|管理人|债务人|债权人|申请人|其他|有关|相关|或者|以及|由|向|或|和|与|及|的|为|是|在|该|本|各|某|经)/u;
const named = (text, kinds) => [...text.matchAll(new RegExp(`[\\p{Script=Han}()]{2,30}?(?:${kinds})`, 'gu'))].map(([x]) => x).filter((x) => x.replace(new RegExp(`(${kinds})$`), '').replace(PLAIN_WORDS, '').length > 1);
function strangers(doc, firm, known) {
  const values = known.split('\n').filter((v) => v.length > 1).sort((a, b) => b.length - a.length);
  const left = (text) => values.reduce((t, v) => t.replaceAll(v, '\n'), norm(text));
  const others = (text, kinds) => named(left(text), kinds).map((x) => x.replace(/^[()]+/, '')).filter((x) => !values.some((v) => v.endsWith(x)));
  const FIRMS = '律师事务所|会计师事务所';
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

export function writeDocument(c, m, node, { base, edits, draft, missing = [] }, { entries, auto, passed }) {
  const [kind, hash] = String(base ?? '').split('|');
  const target = [DOCS, fileName(m.title), `${fileName(node.title)}.docx`];
  const path = join(c.folder, ...(node.state === 'todo' ? target : node.file.split('/')));
  const again = kind === '文书';
  if (!hash && kind !== '起草') throw new Error('base 照 next_step 给的原样写');
  if (again !== (node.state !== 'todo')) throw new Error('这份文书已经写出过，或刚被改回未出，请重新调 next_step 再写');
  if (!again) {
    guard(m, node);
    const told = [...entries, ...auto, ...missing].map((x) => x?.name);
    const silent = (builtin.documents[node.title]?.facts ?? []).filter((name) => !told.includes(name));
    if (silent.length) throw new Error(`这几项没有交代：${silent.join('、')}。找到的写进 values，查过没有的、不适用的写进 missing`);
  }

  const mine = again ? reviewed(c, node).filter((e) => ![...entries, ...auto].some((x) => x.name === e.name && (!listed(c, e.name) || same(x.value, e.value)))) : [];
  const all = [...entries, ...auto, ...mine];
  const known = [...all.map((e) => e.value), ...c.decided.map((d) => d.value), ...c.notes].map(norm).join('\n');
  const quotes = norm(all.filter((e) => !e.unsure).map((e) => `${e.value}\n${e.quote ?? ''}`).join('\n'));
  // 没核对上的、说法不一致的，写到哪里黄到哪里；太短的数字到处都有，只认整格
  const parts = (e) => e.value.split(/[、；;]/).filter(Boolean);
  const doubted = [...entries, ...auto, ...(again ? mine.filter((e) => waiting(c, node).some((w) => w.name === e.name)) : [])].filter(open).flatMap(parts);
  const tiny = (v) => norm(v).length <= 3 && /\d/.test(v);
  // 去掉有依据的值以后还剩下的字
  const values = all.flatMap((e) => [e.value, ...parts(e)]).map(norm).sort((a, b) => b.length - a.length);
  const rest = (text) => values.reduce((t, v) => t.replaceAll(v, '\n'), norm(text));
  // 没有依据的日期、案号、金额、号码，由程序标黄，不靠模型自觉。
  const flagged = new Set();
  const doubt = (text, asked = '', whole = false) => {
    const backed = (v) => has(known, v) || has(norm(asked), v); // 律师点名时说的话也是依据
    if ((whole && !backed(text) && /[\p{L}\p{N}]/u.test(rest(text))) || [...text.matchAll(DATA)].some(([x]) => !backed(x))) flagged.add(text);
    else if (!doubted.some((v) => tiny(v) && norm(v) === norm(text))) return false;
    return true;
  };
  // 自己拟的内容也算没有依据：新写的话要有 basis，而且里面真有那处查到的值；拿不出或对不上的整段标黄。limit 是不写依据也行的字数。
  const files = [...allFiles(c).map((f) => f.name), ...docsOf(c).map(({ n }) => n.file)].map(norm);
  let loose = 0;
  const fixed = fixedOf(node);
  // 通行做法里夹着的案件事实，一句一句看
  const alleged = (text) => { const x = rest(text); return factual(x) && !x.split(/[。;,:、\n]/).every((y) => !y || has(quotes, y)); };
  const invented = ({ text = '', old = '', asked = '', basis }, limit) => {
    const from = norm(basis);
    if (/^律师:|《[^》]+》第[^条]{1,12}条/.test(from) || all.some((e) => !e.unsure && (from.includes(norm(e.name)) || files.some((f) => from.includes(f) && norm(e.source).includes(f))) && parts(e).some((v) => has(norm(text), v)))) return false;
    if (isPractice(fixed, basis) && !alleged(text)) return false;
    if (/^(特此|此致|附件|附:)/.test(norm(text)) && text.length <= 30) return false;
    const had = [old, asked].map(norm).join('\n');
    const fresh = rest(text.replace(/【[^】]*】|⟪[^⟫]*⟫/g, '')).split(/[。;,:、\n]/).filter((x) => x && !had.includes(x) && !has(quotes, x) && !isSystem(fixed, x)).join('');
    if (fresh.length <= limit) return false;
    loose++;
    return true;
  };
  let doc;
  if (kind === '起草') {
    if (!draft?.length || edits) throw new Error('没有空白模板，只交 draft');
    doc = openDocx(readFileSync(LAYOUT));
    const each = (d) => d.text.split(/(⟪[^⟫]*⟫|【[^】]*】)/).map((part, i) => (i % 2 ? part : part.replace(/[^。；;]+[。；;]?/g, (x) => (invented({ ...d, text: x }, 0) ? `⟪${x}⟫` : x)))).join('');
    compose(doc, draft.map((d) => (typeof d?.text === 'string' && isPractice(fixed, d.basis) ? { ...d, text: each(d) } : d)).map((d) => ({
      ...d,
      text: typeof d?.text !== 'string' ? d?.text : !isPractice(fixed, d.basis) && invented(d, (d.style ?? '正文') === '正文' ? 0 : 20) ? `⟪${d.text.replace(/[⟪⟫]/g, '')}⟫` : d.text.split(/(⟪[^⟫]*⟫|【[^】]*】)/)
        .map((part, i) => (i % 2 ? part : part.replace(DATA, (v) => (doubt(v) ? `⟪${v}⟫` : v)))).join(''),
    })));
  } else {
    if (!edits?.length || draft) throw new Error('有底稿，只交 edits');
    const own = again ? path : templateOf(c, node, kind.startsWith('自带/') ? null : kind).path;
    const buf = readFileSync(own);
    if (sum(buf) !== hash) throw new Error('底稿变了（律师可能刚改过），请重新调 next_step 再写');
    doc = openDocx(buf);
    if (!again) scrub(doc);
    const untouched = node.hash === hash; // 上次写出后律师没动过
    const lines = rows(doc);
    const kept = (e) => e?.op !== 'highlight' || again || !isPromise(fixed, e.old ?? lines[Number(/^p(\d+)$/.exec(e.at)?.[1])] ?? '');
    applyEdits(doc, edits.filter(kept).map((e) => {
      if (!e || e.highlight) return e;
      const self = e.asked?.startsWith('自查');
      if (self && !untouched) e = { ...e, asked: undefined };
      const text = [e.text, ...(e.rows ?? []).flat()].filter((x) => typeof x === 'string').join('\n');
      const writes = text && ['fill', 'replace', 'insert', 'insert_row'].includes(e.op);
      const made = ['insert', 'replace'].includes(e.op) && text && invented(self ? { ...e, asked: '' } : e, e.op === 'insert' ? 0 : 3);
      return made || (writes && doubt(text, self ? '' : e.asked, e.op === 'fill')) ? { ...e, highlight: true } : e;
    }), !again);
  }
  paint(doc, doubted.filter((v) => !tiny(v)), spans);
  const firm = all.find((e) => e.name === FIRM_FACT && !open(e))?.value;
  const before = [...(c.decided.find((d) => d.name === FIRM_FACT)?.was ?? []), ...(again ? node.used ?? [] : []).filter((e) => e.name === FIRM_FACT).map((e) => e.value)];
  letterhead(doc, firm, before.filter((v) => !same(v, firm)), spans);
  const foreign = again || kind === '起草' ? [] : strangers(doc, firm, known);
  const pictures = again || kind === '起草' || kind.startsWith('自带/') ? [] : pictured(doc);

  put(c, m, node, path, doc);
  if (!again) {
    node.file = target.join('/');
    for (const key of ['from', 'maybe', 'elsewhere']) delete node[key];
  }
  keepWritten(c.folder, node.file, rows(doc));
  const written = norm(rows(doc).join('\n'));
  node.used = [...entries, ...auto.filter((e) => parts(e).some((v) => has(written, v))), ...mine].map(({ why, settled, ...e }) => e);
  delete node.skip;
  return { path: where(c, node.file), flagged: [...flagged], foreign, pictures, loose, confirm: fixed?.confirm, doubtful: entries.filter((e) => e.unsure), passed, missing: again ? [] : missing, spoken: entries.filter((e) => norm(e.source).startsWith('律师:')) };
}

// ---- 打开 ----

// 用电脑默认的程序打开。路径不拼进命令，Windows 上经环境变量传。
export function openFile(path, shown) {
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
