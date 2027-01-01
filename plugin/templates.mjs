// 空白模板：一份文书用哪一份，认出几处空。节点上的 tpl 是指定用的，tplPassed 是名称碰巧一样、不用的，tplOld 是换掉的上一份。
import { createHash } from 'node:crypto';
import { chmodSync, existsSync, mkdirSync, readFileSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, dirname, join } from 'node:path';
import { docOf, templateUrl } from './builtin.mjs';
import { blankOut, countBlanks, countSlots, everyRow, openDocx, plainRows, scrub } from './docx.mjs';
import { allFiles, docsOf, firmFacts, has, norm, spots } from './evidence.mjs';
import { flowOf } from './flows.mjs';
import { fullPath, nfc, unquote } from './store.mjs';

// 认得出是 Word 的；能当模板的只有 .docx。
export const WORD = /\.(docx?|wps|dotx?|rtf)$/i;
export const templatesIn = (c) => allFiles(c).filter((f) => f.kind === '模板' && /\.docx$/i.test(f.name));
const titled = (f, title) => nfc(basename(f.name)).replace(/\.docx$/i, '') === title;

export const isBuiltin = (name) => name.startsWith('自带/');
// 来源那张流程里的同一个节点。整张换过的，记着原来的 id（also）；没记上的照阶段和名称认；已经是别的节点的不算。
export function inFlow(c, node, flow) {
  const all = flow.modules.flatMap((m) => m.nodes.map((n) => ({ m, n })));
  const exact = all.find(({ n }) => n.id === node.id) ?? all.find(({ n }) => n.also?.includes(node.id));
  if (exact) return exact.n;
  const stage = c.modules.find((m) => m.nodes.some((n) => n.id === node.id))?.title;
  const ids = new Set(c.modules.flatMap((m) => m.nodes.map((n) => n.id)));
  return all.find(({ m, n }) => m.title === stage && n.title === node.title && !ids.has(n.id))?.n;
}
// 流程里的一份。给自带图配的叫「本所」的。
const inThe = (flow, { name, path }) => (flow.builtin ? { kind: '本所', name: `本所/${flow.name}/${shortName(name)}`, path } : { kind: '我的流程', name: `我的流程/${flow.id}/${shortName(name)}`, path });
// 给人看的名称，不带流程的编号
export const shownName = (name) => name.replace(/^(我的流程|本所)\/[^/]+/, '$1');
export const shared = (t) => ['我的流程', '本所'].includes(t?.kind);
// 一次要看许多节点的，先备好：「模板」里有哪些，来源是哪张流程，那张的「模板」里有哪些。
export const kit = (c, flow = flowOf(c)) => ({ own: templatesIn(c), flow, theirs: flow && templatesIn(flow) });
// 用哪份：这个节点指定的、案件里同名的；来源那张流程里同一个节点现在的；自带的；都没有回空，从头起草。
// kind 是本案、我的流程、本所或自带，name 是出文书时记的底稿名。
export function templateOf(c, node, { own, flow, theirs } = kit(c)) {
  const name = docOf(node).template;
  const mine = own.find((f) => f.name === node.tpl) ?? (c.flow ? undefined : own.find((f) => !node.tplPassed?.includes(f.name) && (basename(f.name) === name || titled(f, node.title))));
  if (mine) return c.flow ? inThe(c, mine) : { kind: '本案', name: mine.name, path: mine.path };
  const tpl = flow && inFlow(c, node, flow)?.tpl;
  const there = tpl && theirs.find((f) => f.name === tpl);
  if (there) return inThe(flow, there);
  return name ? { kind: '自带', name: `自带/${name}`, path: templateUrl(name) } : null;
}

// 指定的那份不在案件或来源流程的「模板」里了（律师删了或改了名），回它原来的名字。
const missing = (node, own) => (node?.tpl && !own.some((f) => f.name === node.tpl) ? shortName(node.tpl) : '');
const shortName = (name) => name.replace(/^(模板|自带|(我的流程|本所)\/[^/]+)\//, '');
export const sum = (buf) => createHash('sha256').update(buf).digest('hex').slice(0, 12);
// 自带的那份现在的样子，一次服务里不会变
const sums = new Map();
function builtinSum(node) {
  const { template } = docOf(node);
  if (template && !sums.has(template)) sums.set(template, sum(readFileSync(templateUrl(template))));
  return sums.get(template);
}
// 换成自己的时候，记下自带那份当时的样子，以后看得出插件更新过没有。来源里早就换过的，照那里记的。
const replaced = (c, node, { flow } = kit(c)) => (!c.flow && flow && inFlow(c, node, flow)?.tpl ? inFlow(c, node, flow).tplBase : builtinSum(node));
// 写文书时记下这个节点用的是哪份，以后看得出换过没有。
export const writtenWith = (c, node, hash) => { // 点名用了另一份的，hash 是那份的
  const t = templateOf(c, node);
  return t ? { name: t.name, hash: hash || sum(readFileSync(t.path)) } : { name: '', ...(hash && { hash }) };
};
// 以前的版本写的没有记：换模板以前补上
export const unnoted = (node) => !!node.file && !node.from && !node.wrote;
export const noteWritten = (c, node) => { if (unnoted(node)) node.wrote = writtenWith(c, node); };
// 已出的这份是用旧模板写的。只认律师换过的：插件更新了自带的、律师在 Word 里改了自己那份、文件没了，都不算。
export function outdated(c, node, things = kit(c)) {
  if (!node.wrote || node.state === 'todo' || templateFor(c, node, things).lost) return false;
  const t = templateOf(c, node, things);
  const [was, now] = [node.wrote.name, t?.name ?? ''];
  if (was === now || [was, now].every((x) => !x || isBuiltin(x))) return false;
  return !t || sum(readFileSync(t.path)) !== node.wrote.hash;
}
// 照名称对上的，记在节点上：以后案件里再来一份同名的，不会悄悄换掉。
export function adopt(c) {
  const things = kit(c);
  for (const n of c.modules.flatMap((m) => m.nodes)) {
    const t = templateOf(c, n, things);
    if (t?.kind !== '本案') continue;
    n.tpl = t.name;
    n.tplBase ??= replaced(c, n);
  }
}

// 改名，用的仍是原来那份模板：照名称找到的先指定下来；用自带的、没有模板的，不换成案件里碰巧叫新名称的。
export function renameNode(c, node, title) {
  const t = templateOf(c, node);
  if (t?.kind === '本案') node.tpl = t.name;
  else if (!node.tpl && !c.flow) node.tplPassed = [...(node.tplPassed ?? []), ...templatesIn(c).filter((f) => titled(f, title)).map((f) => f.name)];
  node.title = title;
}

// 给面板和模型看的：{ kind, file }，没有模板的没有这两样；lost 是该用的那份找不到了。
export function templateFor(c, node, things = kit(c)) {
  const t = templateOf(c, node, things);
  const lost = missing(node, things.own) || (t?.kind !== '本案' && things.flow && missing(inFlow(c, node, things.flow), things.theirs));
  // 换成自己的以后，自带的那份又更新过
  const base = t && (ownKind(c, t) ? node : shared(t) ? inFlow(c, node, things.flow) : null)?.tplBase;
  return { ...(t && { kind: t.kind, file: shortName(t.name) }), ...(lost && { lost }), ...(base && base !== builtinSum(node) && { newer: true }) };
}
// 再加上认出几处空，打不开的带 bad。
function inspect(c, node) {
  const t = templateOf(c, node);
  const at = templateFor(c, node);
  if (!t) return at;
  try {
    const doc = scrub(openDocx(readFileSync(t.path)));
    const left = t.kind === '自带' ? [] : foreignIn(doc, node, t.kind === '本案' ? knownIn(c) : []);
    return { ...at, blanks: countBlanks(doc), ...(left.length && { left }) };
  } catch (e) {
    return { ...at, bad: e.message };
  }
}

// 没有依据就要标黄的写法：日期、案号、金额、号码。
export const DATA = /\d{2,4}年\d{1,2}月(?:\d{1,2}日)?|[（(]\d{4}[）)][^\s，。；、]{1,14}?号|\d[\d,]*(?:\.\d+)?万?元|\d{7,}/g;
export const FIRMS = '律师事务所|会计师事务所';
const PLAIN_WORDS = /^.*(委托|聘请|选聘|聘任|指定|所在|所属|担任|接受|管理人|债务人|债权人|申请人|其他|有关|相关|或者|以及|由|向|或|和|与|及|的|为|是|在|该|本|各|某|经)/u;
export const named = (text, kinds) => [...text.matchAll(new RegExp(`[\\p{Script=Han}()]{2,30}?(?:${kinds})`, 'gu'))].map(([x]) => x).filter((x) => x.replace(new RegExp(`(${kinds})$`), '').replace(PLAIN_WORDS, '').length > 1);
// 模板里留着的别的案件的内容：律所、公司、法院、案号、日期、金额、电话。只认写全了名称的，「有限责任公司」「所在地人民法院」这类统称不算；
// 紧挨着空的是半截名称；法律的日期、数额也不算。known 是本案和本所的写法。
const LEAD = /^.*(关于|债务人|债权人|申请人|受理|委托|聘请|指定|提交|附|根据|提请|请求|移交给|报告|管理人|清算组|股东|担保人|抵押人|原告|被告|第三人)|^(由|向|对|与|和|及|经|系|为|是|在|致|即|如|若|至|将|从|被|按|给)/u;
const GENERIC = /以上|以下|各地|各级|所在|住所|辖区|设立|成立|独资|关联|控股|上市|转让|组织形式|变更|拍卖|评估|其他|同一|有权|融资租赁|若为|清算过程/;
const FULL = /^.{2,}([省市区县州旗盟]|铁路|海事|金融|互联网|知识产权).{0,8}法院$|^(?!(股份|有限|责任|集团)+公司).{2,}(有限|有限责任|集团)公司$|^.{2,}(律师|会计师)事务所$/u;
// 「授权委托书和律师事务所函」里截出来的「书和律师事务所」
const JOINED = new RegExp(`(书|函|证|证明|证件|表|状|合同|材料|手续)[和与及或](${FIRMS})$`);
const STATUTE = /^\s*(起)?(通过|施行|颁布|公布|发布|修订|修正|以下|以上|以内)/;
const MARKS = new RegExp(`0\\d{2,3}[- ]\\d{7,8}|(?<!\\d)1\\d{2}[- ]?\\d{4}[- ]?\\d{4}(?!\\d)|(?<!\\p{Script=Han})〔\\d{4}〕[^\\s，。；、]{1,14}?号|${DATA.source}`, 'gu');
function trimmed(x) {
  for (let now = x; ; x = now) {
    now = x.replace(/^.*[()](?=[^()]{4,}$)/, '').replace(LEAD, '');
    if (now === x) return x;
  }
}
function leftovers(rows, known) {
  const values = known.map(norm).filter((v) => v.length > 3);
  const names = (row) => [...row.matchAll(new RegExp(`[\\p{Script=Han}()]{2,40}?(?:${FIRMS}|公司|法院)`, 'gu'))]
    .map(({ 0: x, index }) => ({ x: trimmed(x), half: x === trimmed(x) && /[X×_＿】某]\s*$/.test(row.slice(0, index)) }))
    .filter(({ x, half }) => !half && FULL.test(x) && !GENERIC.test(x) && !JOINED.test(x)).map(({ x }) => x);
  const found = rows.flatMap((row) => [...names(norm(row)), ...[...row.matchAll(MARKS)].filter(({ 0: x, index }) => !STATUTE.test(row.slice(index + x.length))).map(([x]) => x)]);
  return [...new Set(found)].filter((x) => !values.some((v) => norm(x).endsWith(v) || v.includes(norm(x))));
}
// 几行字里认得出的公司、律所、案号、电话，连本所的。导出给别人以前看。
export const toldBy = (rows) => leftovers(rows, []);
// 一个案件里的人和公司叫什么、案号、电话：案件名称里的，和出文书时用过、律师定过的。
const WHO = /名称|姓名|人$|股东|案号|电话/;
export const partiesOf = (c) => [...new Set([nfc(c.name).replace(/(破产|重整|和解|强制|清算|一案|案$).*$/, ''), ...[...c.decided, ...docsOf(c).flatMap(({ n }) => n.used ?? [])].filter((x) => WHO.test(x.name)).map((x) => nfc(x.value))])].filter((x) => x.length > 1 && x.length <= 40);
// 留着的旧内容里，去掉自带那份里本来就有的（法律写明的数额）。
export function foreignIn(doc, node, known) {
  const { template } = docOf(node);
  const own = template ? norm(plainRows(openDocx(readFileSync(templateUrl(template)))).join('\n')) : '';
  return leftovers(plainRows(doc), [...Object.values(firmFacts()), ...known]).filter((x) => !has(own, x));
}
// 一份 Word 能不能当模板：认出几处空、留着什么、像不像办过的成品（空很少，具体的日期、金额、案号很多）。
export function check(buf, node, known) {
  const doc = scrub(openDocx(buf));
  const blanks = countBlanks(doc);
  const left = foreignIn(doc, node, known);
  // 给以后的案件用时，本案自己的内容也是旧内容，所以不看 known
  const all = foreignIn(doc, node, []);
  const named = all.some((x) => /\d.*号$/.test(x)) && all.some((x) => !/\d/.test(x)); // 案号和名称都写全了
  const finished = (blanks <= 3 && all.filter((x) => /\d/.test(x)).length >= 4) || (countSlots(doc) <= 3 && named);
  return { blanks, left, ...(finished && { finished }) };
}

// ---- 办过的成品，清空旧案内容再当模板 ----

const GUESS = [[/法院$/, '法院'], [/号$/, '案号'], [/年.*月/, '日期'], [/元$/, '金额'], [/^[\d -]+$/, '电话'], [new RegExp(`(公司|${FIRMS})$`), '名称']];
// 清掉以后那个空叫什么，写成【联系人】这样。模型起的名称里不许又带着旧内容。
function blankName({ text, is }, all) {
  const name = is.replace(/[【】⟦⟧⟪⟫]/g, '');
  const fine = name && name.length <= 12 && !/\d/.test(name) && !all.some((x) => name.includes(x.text));
  return fine ? name : GUESS.find(([test]) => test.test(text))?.[1] ?? '待填';
}
// 模型或面板交来的几样，都要在原文里。
function listOf(list, rows) {
  if (!Array.isArray(list)) throw new Error('old、clear 要是列表，一处一条');
  const items = list.map((x) => ({ text: nfc(x?.text), is: nfc(x?.is) })).filter((x, i, every) => every.findIndex((y) => y.text === x.text) === i);
  const odd = items.filter((x) => norm(x.text).length < 2 || !countOf(x.text, rows));
  if (odd.length) throw new Error(`没有存。原文里没有，或太短、分不清是哪一处：${odd.map((x) => x.text).join('、')}。照原文一字不差抄`);
  return items;
}
const countOf = (text, rows) => rows.reduce((n, row) => n + spots(row, text).length, 0);
// 一份成品里的旧案内容：模型看出来的 old，加上程序认得的。不给 old 就先回全文，请模型看。
export function oldIn(node, path, old) {
  const doc = scrub(openDocx(readFileSync(path)));
  const rows = everyRow(doc);
  if (!old) return { rows };
  const given = listOf(old, rows);
  // 程序截出来的名称前面可能多粘了字，和模型列的是同一个就不再列
  const more = foreignIn(doc, node, []).filter((x) => countOf(x, rows) && !given.some((y) => norm(y.text).includes(norm(x)) || norm(x).includes(norm(y.text)))).map((text) => ({ text, is: '' }));
  return { items: [...given, ...more].map((x, _, all) => ({ text: x.text, is: blankName(x, all), count: countOf(x.text, rows) })) };
}
// 清过的副本，原件不动。有清不掉的就不给。
export function cleaned(node, path, clear) {
  const doc = scrub(openDocx(readFileSync(path)));
  const list = listOf(clear, everyRow(doc));
  const { buf, stuck, noted } = blankOut(doc, list.map((x) => ({ text: x.text, blank: `【${blankName(x, list)}】` })), spots);
  if (stuck.length) throw new Error(`没有存。这几样没能清干净，多半拆在两段里：${stuck.join('、')}。请照原文分成几截分别列进 old，再请律师勾；律师说不清的，就不放进 clear`);
  return { buf, noted, count: list.length, left: foreignIn(openDocx(buf), node, []) };
}

// 不随便带进流程的，回原因。给以后的案件用，所以本案自己的当事人、案号留在里面也不行。
export function doubt(node, path) {
  try {
    return check(readFileSync(path), node, []).finished ? '像是办过的成品' : '';
  } catch {
    return '打不开';
  }
}
// 本案自己的写法，模板里留着也不是别的案件的。
const knownIn = (c) => (c.flow ? [] : [c.name, ...c.decided.map((d) => d.value), ...docsOf(c).flatMap(({ n }) => (n.used ?? []).map((e) => e.value))]);

// ---- 换模板 ----

// 律师给的一份 Word：本案「模板」里的名字，或电脑上的完整路径。
export function pick(c, node, input) {
  const given = unquote(nfc(input));
  const inCase = templatesIn(c).find((f) => [f.name, shortName(f.name), nfc(f.path)].includes(given.replace(/^模板\\/, '模板/')));
  const path = inCase?.path ?? fullPath(given);
  if (!existsSync(path)) throw new Error(`找不到：${path}`);
  if (statSync(path).isDirectory()) throw new Error(`这是一个文件夹，模板要一份 .docx：${path}`);
  if (WORD.test(path) && !/\.docx$/i.test(path)) throw new Error(`「${basename(path)}」还不能当模板。请用 Word 或 WPS 打开，另存为 .docx，再选那一份`);
  if (!/\.docx$/i.test(path)) throw new Error(`「${basename(path)}」不是 Word 文件，模板要一份 .docx`);
  try {
    return { name: inCase?.name, path, file: inCase ? shortName(inCase.name) : basename(path), from: inCase ? shortName(inCase.name) : path, ...check(readFileSync(path), node, knownIn(c)) };
  } catch (e) {
    throw new Error(`「${basename(path)}」打不开：${e.message}。没有换`);
  }
}
// 放进案件或流程的「模板」。内容一样的不重复放；同名而内容不同、或 others 里有节点记着这个名字的，另起名字。
export function putTemplate({ folder }, others, file, buf) {
  const [, stem, ext] = /^(.*)(\.docx)$/i.exec(file);
  for (let i = 1; ; i++) {
    const name = `模板/${stem}${i > 1 ? `（${i}）` : ''}${ext}`;
    const path = join(folder, ...name.split('/'));
    if (existsSync(path) && readFileSync(path).equals(buf)) return name;
    if (existsSync(path) || others.some((n) => [n.tpl, n.tplOld?.tpl].includes(name))) continue;
    mkdirSync(dirname(path), { recursive: true });
    writeFileSync(path, buf);
    return name;
  }
}
// 放进案件的；别的节点不因为同名跟着换。
function takeIn(c, node, file, buf) {
  const others = [...c.modules.flatMap((m) => m.nodes), ...(c.removed ?? []).map((x) => x.node)].filter((n) => n !== node);
  const had = others.map((n) => templateOf(c, n)?.name);
  const name = putTemplate(c, others, file, buf);
  others.forEach((n, i) => { if (templateOf(c, n)?.name === name && had[i] !== name) n.tplPassed = [...(n.tplPassed ?? []), name]; });
  return name;
}
// 换成「模板」里的 tpl；不给就是不用自己的，回到来源的、自带的，或从头起草。原来那份留作「上一份」。
export function swap(c, node, tpl) {
  if (!c.flow) noteWritten(c, node);
  const t = templateOf(c, node);
  // 现在那份的文件已经没了的，上一份仍是原来那个
  if (ownKind(c, t)) node.tplOld = { tpl: c.flow ? node.tpl : t.name };
  else if (!missing(node, templatesIn(c))) node.tplOld = {};
  delete node.tplKept;
  if (tpl) Object.assign(node, { tpl, tplBase: replaced(c, node) });
  else dropOwn(c, node);
}
// 在案件里是本案的，在流程里是流程自己的。
const ownKind = (c, t) => (c.flow ? shared(t) : t?.kind === '本案');
// 不用本案的：跟着来源走。
export function dropOwn(c, node) {
  delete node.tpl;
  delete node.tplBase;
  delete node.tplKept;
  if (!c.flow) node.tplPassed = templatesIn(c).map((f) => f.name);
  return node;
}
// 来源里要没有这一份了：照现在用的留一份在案件里。
export function keepOwn(c, node, t, flow) {
  const buf = readFileSync(t.path);
  const had = templatesIn(c).map((f) => f.name);
  node.tpl = takeIn(c, node, basename(t.name), buf);
  node.tplKept = { flow, tpl: node.tpl, hash: sum(buf), ...(!had.includes(node.tpl) && { added: true }) };
  if (node.wrote?.name === t.name) node.wrote.name = node.tpl; // 还是那一份，换了地方
}

// 流程里又有了（删节点撤销了）：当时留的那份收回，仍跟着流程。律师动过的、换过的不收。others 是案件里全部记着模板的节点。
export function giveBack(c, node, flow, others) {
  const { tpl, hash, added, flow: from } = node.tplKept ?? {};
  const path = tpl && join(c.folder, ...tpl.split('/'));
  if (from !== flow.id || node.tpl !== tpl || !existsSync(path) || sum(readFileSync(path)) !== hash) return;
  const things = kit(c, flow);
  const t = templateOf(c, dropOwn(c, structuredClone(node)), things);
  if (!shared(t) || sum(readFileSync(t.path)) !== hash) return;
  dropOwn(c, node);
  if (node.wrote?.name === tpl) node.wrote.name = t.name;
  if (added && !others.some((n) => n !== node && [n.tpl, n.tplOld?.tpl, n.wrote?.name].includes(tpl))) rmSync(path, { force: true });
}

// 下面三样，c 是案件就只用在本案，是流程就以后都用。回要说的话，前面由调用的补上文书名称。
const scope = (c) => (!c.flow ? '，只用在本案' : c.builtin ? `，记成给自带的「${c.name}」配的模板` : `，已写进我的流程「${c.name}」`);
export function use(c, node, { name, path, file, buf }) { // buf 是清过旧内容的副本，或流程包里律师点过头的：不再查
  const why = c.flow && !buf && doubt(node, path);
  if (why) throw new Error(`「${file}」${why}，里面有旧案的内容，不能直接存下来以后都用。先清空旧内容、另存一份再换`);
  const tpl = name || takeIn(c, node, file, buf ?? readFileSync(path));
  if (node.tpl === tpl) return `${c.flow ? '以后都用的' : '用的'}已经是「${shortName(tpl)}」`;
  swap(c, node, tpl);
  return `${c.flow ? '以后都用' : '改用'}「${shortName(tpl)}」${scope(c)}`;
}
// 把自带的复制一份成自己的，律师在 Word 里改。
export function copy(c, node) {
  const t = templateOf(c, node);
  if (t?.kind !== '自带') throw new Error('用的不是自带的模板，直接打开改就行');
  swap(c, node, takeIn(c, node, shortName(t.name), readFileSync(t.path)));
  return `${c.flow ? '以后都用' : '改用'}复制出来的「${shortName(node.tpl)}」${scope(c)}，打开在 Word 里改，存盘就生效`;
}
// 只有两条退路：上一份，和来源里的那份（我的流程的或自带的）。
export function back(c, node, to) {
  const { prev, base } = exits(c, node);
  if (to === '来源') {
    if (!base) throw new Error('没有换过模板，或来源里没有这一份，不用换回');
    swap(c, node);
  } else {
    if (!prev) throw new Error('没有上一份模板可以换回');
    swap(c, node, node.tplOld.tpl);
  }
  const t = templateFor(c, node);
  const from = t.kind && `${t.kind}的「${t.file}」`;
  return c.flow ? `以后都${from ? `用回${from}` : '从头起草'}${scope(c)}` : `换回${from || '从头起草'}`;
}
// 退路是流程那里的，带 always：换回去，用这张流程的案件都跟着变。
function exits(c, node, things = kit(c)) {
  const now = templateOf(c, node, things);
  const bare = dropOwn(c, structuredClone(node));
  const lost = missing(node, things.own);
  const base = (ownKind(c, now) || lost) && templateFor(c, bare, things);
  const before = node.tplOld?.tpl ? { ...node, tpl: node.tplOld.tpl } : bare;
  const was = node.tplOld && !missing(before, things.own) && templateOf(c, before, things);
  const prev = was !== undefined && (was === null || ownKind(c, was)) && was?.name !== now?.name && templateFor(c, before, things);
  const source = !c.flow && now?.kind !== '本案' && !lost && things.flow && inFlow(c, node, things.flow);
  const there = source ? exits(things.flow, source) : {};
  const always = (x) => x && { ...x, always: true };
  return Object.fromEntries(Object.entries({ prev: prev || always(there.prev), base: base && (base.kind || lost) ? base : always(there.base) }).filter(([, x]) => x));
}
// 来源里的同一份文书，模板换在那里，以后都用。没有的回原因。
export function atSource(c, node, { flow } = kit(c)) {
  if (!c.source) return { why: '这个案件的流程图没有来源。想以后都用，先在编辑页最下面另存为我的流程' };
  if (!flow) return { why: `来源「${c.source.name}」找不到了，或读不出来，只能用在本案` };
  const there = inFlow(c, node, flow);
  return there ? { flow, there } : { why: `《${node.title}》只在本案有，来源「${flow.name}」里没有。想以后都用，先存回或另存成我的流程` };
}
// 模板页要的：现在用的、能换回哪份、「模板」里有哪些可选。
export const page = (c, node) => ({ ...inspect(c, node), ...exits(c, node), old: outdated(c, node), ...(!c.flow && { only: atSource(c, node).why }), choices: c.flow ? [] : templatesIn(c).map((f) => shortName(f.name)) });

// 打开看的那一份：本案的、我的流程的就是原件，改完存盘就生效；自带的给只读副本，免得改坏。
export function toOpen(c, node, builtin) {
  const { template } = docOf(node);
  if (builtin && !template) throw new Error(`《${node.title}》没有自带的模板`);
  const t = builtin ? { kind: '自带', name: `自带/${template}`, path: templateUrl(template) } : templateOf(c, node);
  if (!t) throw new Error(`《${node.title}》没有模板，会从头起草`);
  if (t.kind !== '自带') return { path: t.path, ...(t.kind === '本案' && { file: t.name }) };
  const buf = readFileSync(t.path);
  const dir = join(tmpdir(), `lawyerbench-${sum(buf)}`);
  const path = join(dir, basename(t.name));
  mkdirSync(dir, { recursive: true });
  if (!existsSync(path) || !readFileSync(path).equals(buf)) { // 正开着的不用再写
    if (existsSync(path)) chmodSync(path, 0o644);
    writeFileSync(path, buf);
  }
  chmodSync(path, 0o444);
  return { path };
}
