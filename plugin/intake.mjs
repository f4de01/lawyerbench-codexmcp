// 导入以后，在本机把每个文件试着打开一遍：能不能读，法院文书里写着的几项关键信息。不经过模型，不花额度。
// 只给律师看导入成没成功；写文书的依据仍由模型去查、程序核对，见 evidence.mjs。
import { existsSync, statSync } from 'node:fs';
import { basename, extname } from 'node:path';
import { carried, filesIn, norm, open, plainDate, same } from './evidence.mjs';
import { probe } from './read.mjs';
import { flowOf } from './flows.mjs';
import { RULES, closest, isBlank, judged, kindsOf, lacking } from './ready.mjs';
import { INBOX, KINDS, keepProbes, localText, probesOf, scanMode } from './store.mjs';
import { inFlow } from './templates.mjs';

const filesOf = (c) => filesIn(c, [INBOX, ...KINDS]);
// 分类只是挪地方，所以不认文件夹
const keyOf = ({ path }) => {
  const { size, mtimeMs } = statSync(path);
  return `${basename(path)}|${size}|${Math.trunc(mtimeMs)}`;
};

// ---- 法院文书里的关键信息 ----

const COURT = ['裁定书', '决定书', '公告'];
const DATE = '(?:\\d{4}|[〇○零一二三四五六七八九]{4})年[\\d一二三四五六七八九十]{1,3}月[\\d一二三四五六七八九十]{1,3}日';
const COMPANY = '([\\p{Script=Han}（）()·A-Za-z\\d]{2,40}?(?:公司|厂|合作社|企业|集团|中心|商店))';
const FIND = {
  债务人: [
    `受理(?:申请人)?[^。，,；;]{2,60}?对(?:被申请人|债务人)?${COMPANY}(?:提出)?的?(?:破产|重整|和解|强制清算)`,
    `受理(?:被申请人|债务人)?${COMPANY}(?:提出)?的?(?:破产|重整|和解|强制清算)`,
    `被申请人[：:]?(?:（[^）]*）)?[：:]?${COMPANY}[，,。]`,
  ],
  案号: ['([（(]\\d{4}[）)]\\p{Script=Han}\\d*(?:破|强清)\\d+号)', '([（(]\\d{4}[）)]\\p{Script=Han}\\d*(?:破申|清申)\\d+号)'],
  受理日期: [`(${DATE})[^。]{0,40}?裁定受理`, `裁定如下[^]*?受理[^]*(${DATE})`],
  管理人: ['指定([\\p{Script=Han}（）()]{2,40}?(?:事务所|公司|清算组))[^。]{0,20}?管理人'],
  清算组: ['指定([\\p{Script=Han}（）()]{2,40}?(?:事务所|公司))(?:担任|为|组成)[^。]{0,20}?清算组'],
};
const NAMES = { 债务人: '债务人名称', 案号: '案号', 受理日期: '受理破产申请日期', 管理人: '管理人机构', 清算组: '清算组机构' };
const tight = (page) => (page?.text ?? '').replace(/\s/g, '').replace(/⟪[^⟫]*⟫/g, '\u0001'); // 没把握的字不拿来显示
const courtKind = (page) => {
  const head = tight(page).slice(0, 200);
  return head.includes('人民法院') && !head.includes('送达回证') ? COURT.findIndex((x) => head.includes(x)) : -1;
};
function factsIn(pages) {
  const kind = courtKind(pages[0]);
  if (kind < 0) return [];
  const text = pages.map(tight).join('');
  return Object.entries(FIND).flatMap(([name, ways]) => {
    for (const way of ways) {
      const value = new RegExp(way, 'u').exec(text)?.[1];
      if (value && !/[X×＊*]{2}/i.test(value)) return [{ name, value: plainDate(value), kind }];
    }
    return [];
  });
}

// ---- 试读 ----

const fresh = (got) => (got?.bad || got?.rules === RULES ? got : undefined); // 认法改过的要重读
const why = (e, ext) => (/password/i.test(e.message) ? '有密码。去掉密码再导入'
  : /\p{Script=Han}/u.test(e.message) ? e.message
    : `打不开，文件可能坏了，或其实不是 ${ext} 文件。在电脑上打开看看，重新存一份再导入`);
async function tryFile(c, { path }) {
  if (!statSync(path).size) return { bad: '是空文件。重新存一份再导入' };
  try {
    // 扫描件先认第一页；是法院文书才接着认，最多六页
    const ocr = { ...localText(c), until: Infinity, turn };
    const { pages, count, scan } = await probe(path, ocr, (first) => (courtKind(first) < 0 ? 1 : 6));
    if (!scan && !pages.some((x) => x.text.trim())) return { bad: '里面没有文字，可能只有图片。另存为 PDF 再导入' };
    const text = pages.map((x) => x.text);
    return { count, scan, facts: factsIn(pages), rules: RULES, kinds: kindsOf(basename(path), text), ...(isBlank(text) && { blank: true }) };
  } catch (e) {
    return { bad: why(e, extname(path)) };
  }
}

// 对话和面板的调用先走：有调用在办时，后台不开始认新的一页。
let calls = 0;
export async function first(work) {
  calls++;
  try {
    return await work();
  } finally {
    calls--;
  }
}
const turn = async () => { while (calls && !stopped) await new Promise((done) => { setTimeout(done, 50); }); };

const running = new Set();
let stopped = false;
export const stop = () => { stopped = true; };
// 在后台读，不占着面板和对话；读一个记一个，面板刷新时看得到。
export async function start(c) {
  if (running.has(c.folder)) return;
  running.add(c.folder);
  try {
    for (;;) {
      const had = probesOf(c.folder);
      const court = (f) => (/裁定|决定|公告/.test(f.name) ? 0 : 1);
      const todo = filesOf(c).filter((f) => !fresh(had[keyOf(f)])).sort((a, b) => court(a) - court(b));
      if (!todo.length) return;
      for (const f of todo) {
        await new Promise(setImmediate); // 先收进来的调用好先办
        await turn();
        if (stopped || !existsSync(c.folder)) return;
        if (!existsSync(f.path)) continue; // 刚被分类挪走，下一轮再读
        const key = keyOf(f);
        const got = await tryFile(c, f);
        if (existsSync(f.path)) keepProbes(c.folder, { [key]: got });
      }
    }
  } catch { /* 文件夹正被挪动或占用，下次打开面板再接着读 */ } finally {
    running.delete(c.folder);
  }
}

// ---- 给面板看的 ----

const scanNote = {
  ok: () => '扫描件，本机认得出字',
  poor: (mode) => (mode === '只用本地' ? '扫描件，本机认不清，要用到时请对照原件' : '扫描件，本机认不清，要用到时由模型看图'),
  fail: (mode) => (mode === '只用本地' ? '图片，本机认不了。另存为 JPG 或 PNG 再导入' : '图片，要用到时由模型看图'),
};
// list 是每个文件的情况，读不出的在前。文件多时很长，只在面板点开时才给。
export function reading(c, wantList) {
  const had = probesOf(c.folder);
  const mode = scanMode();
  const files = filesOf(c).map((f) => {
    const got = fresh(had[keyOf(f)]);
    const bad = !!got?.bad || (got?.scan === 'fail' && mode === '只用本地');
    return { name: f.name, kind: f.kind, got, bad, note: !got ? '还没试读' : got.bad ?? [scanNote[got.scan]?.(mode), got.count > 1 && `${got.count} 页`].filter(Boolean).join('，') };
  });
  const bad = files.filter((f) => f.bad);
  const left = files.filter((f) => !f.got).length;
  return {
    reading: { total: files.length, ok: files.length - bad.length - left, bad: bad.length, left },
    known: known(c, files),
    ...(wantList && { list: [...bad, ...files.filter((f) => !f.bad)].map(({ name, note, bad: failed }) => ({ name, note, ...(failed && { bad: true }) })) }),
  };
}
// 能读的材料各是哪几种。读不出的不算，还没试读的先看文件名。
function materials(c) {
  const had = probesOf(c.folder);
  return filesIn(c, ['材料', INBOX]).map((f) => ({ ...f, got: fresh(had[keyOf(f)]) }))
    .map((f) => ({ name: f.name, kinds: f.got?.bad || (f.got?.blank && f.kind === INBOX) ? [] : f.got?.kinds ?? kindsOf(basename(f.name)) }));
}
// 每个没出的节点还没认出哪样材料，见 ready.mjs。一份材料都没有时不判断。
export function lacks(c) {
  const files = materials(c);
  const flow = c.modules.some((m) => m.nodes.some((n) => !judged(n) && !n.kinds)) ? flowOf(c) : null;
  return lacking(c.modules, files.length ? files.flatMap((f) => f.kinds) : null, (n) => n.kinds ?? (flow && inFlow(c, n, flow)?.kinds));
}
// 律师自己加的这份写出来了，记下用到的是哪几种材料：sources 是写着出处的那些话。一份材料像好几种的，只记最具体的一种。
export function learn(c, node, sources) {
  if (judged(node) || node.kinds) return;
  const said = norm(sources.join('\n'));
  const kinds = [...new Set(materials(c).filter((f) => f.kinds.length && said.includes(norm(f.name))).map((f) => closest(f.kinds)))];
  if (kinds.length) node.kinds = kinds;
}
// 法院文书里读到的：照裁定书、决定书、公告的顺序，同一种里认不清的扫描件排在后面。
function courtFacts(files) {
  const facts = files.filter((f) => ['材料', INBOX].includes(f.kind)).flatMap((f) => (f.got?.facts ?? []).map((x) => ({ ...x, source: basename(f.name), poor: f.got.scan === 'poor' }))).sort((a, b) => a.kind - b.kind || a.poor - b.poor);
  return (name) => facts.filter((x) => x.name === name && !(name === '案号' && /[破清]申/.test(x.value) && facts.some((y) => y.name === name && !/[破清]申/.test(y.value))));
}
// 律师定过、写文书时核对过的最先。
function known(c, files) {
  const read = courtFacts(files);
  return Object.entries(NAMES).flatMap(([name, full]) => {
    const used = carried(c, full);
    if (used && !open(used)) return [{ name, value: used.value, source: used.source }];
    const [first, ...rest] = read(name);
    if (!first) return [];
    const other = rest.find((x) => !same(x.value, first.value));
    return [{ name, value: first.value, source: first.source, ...(other && { other: `${other.value}（${other.source}）` }) }];
  });
}
// full 是文书里的名称，如「管理人机构」
export function courtSays(c, full) {
  const had = probesOf(c.folder);
  const name = Object.keys(NAMES).find((k) => NAMES[k] === full);
  return courtFacts(filesOf(c).map((f) => ({ ...f, got: fresh(had[keyOf(f)]) })))(name)[0];
}
