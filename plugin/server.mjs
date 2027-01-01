// 律师工作台：本地 stdio MCP 服务，只用 Node 自带的模块。案件都是本机文件夹，读写在 store.mjs，出文书在 documents.mjs。
import { existsSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { createInterface } from 'node:readline';
import { claimAll, pendingText, propose } from './claims.mjs';
import { VERSION, builtinNames } from './builtin.mjs';
import { STYLES } from './docx.mjs';
import { OLD, addNote, askPeople, asks, brief, caseFile, confirmOf, decide, dropNote, due, garbledText, oldDocs, openFile, overview, readDoc, search, waitingFiles, weigh, writeDocument } from './documents.mjs';
import { allFiles, docsOf } from './evidence.mjs';
import { answerOffers, offers, peopleText, setPeople } from './firm.mjs';
import { EXPORTS, OFFICE, officeNow, planPack, writePack } from './pack.mjs';
import { importPack, lookInto } from './unpack.mjs';
import { bringOld, brokenFlows, copyFlow, createFlow, findFlow, flows, flowsFolder, ownFlow, readGraph, renameFlow } from './flows.mjs';
import { first, lacks, reading, start, stop } from './intake.mjs';
import { catchUp, edit, gone, loadGraph } from './outline.mjs';
import { paged, readContent } from './read.mjs';
import { compare, useBatch } from './batch.mjs';
import { changeFlow, changeFlowTemplates, changeTemplate, deleteFlow, plan as planSave, save, teach, usersOf } from './saving.mjs';
import { isBankruptcy } from './ready.mjs';
import { adopt, atSource, kit, oldIn, outdated, page, pick, templateFor, toOpen } from './templates.mjs';
import { INBOX, KINDS, LOCAL_ONLY, SCAN_MODES, misnamed, caseFiles, checkModules, countFiles, createCase, deleteCase, everyCase, findCase, importFiles, firmInfo, keepOld, loadCases, nfc, ocrFor, readAlpha, removeCase, removedCases, repairNames, restoreCase, scanMode, sentPages, setFirmInfo, setScanMode, sortFiles, updateCase, where } from './store.mjs';

const CARD = 'ui://lawyerbench/card.html';
const MIME = 'text/html;profile=mcp-app';
const VERSIONS = ['2025-11-25', '2025-06-18', '2025-03-26', '2024-11-05'];
const local = (name) => readFileSync(new URL(name, import.meta.url), 'utf8');
const ICON = local('./assets/icon.svg').trim();

// 按图的顺序排出要出的文书。「本案不需要」不算；「有这种情形才出」要等用户说有才算；「几份里选一份」整组算一份。
function plan(modules) {
  const items = [];
  for (const m of modules) {
    const groups = new Set();
    for (const n of m.nodes) {
      if (n.skip || groups.has(n.choice)) continue;
      const wanted = (x) => x.state !== 'todo' || !x.conditional;
      if (!n.choice) {
        if (wanted(n)) items.push({ module: m.title, nodes: [n] });
        continue;
      }
      groups.add(n.choice);
      const group = m.nodes.filter((x) => x.choice === n.choice && !x.skip && wanted(x));
      const chosen = group.filter((x) => x.state !== 'todo');
      if (group.length) items.push({ module: m.title, nodes: chosen.length ? chosen : group });
    }
  }
  return items;
}

function summary(c) {
  const items = plan(c.modules);
  const lack = lacks(c);
  const todo = items.filter((x) => x.nodes[0].state === 'todo');
  // 材料还没有的先跳过；都没有，仍从最前面那份来。不是破产、强制清算的流程，就照图上的顺序
  const next = (isBankruptcy(c.modules) && todo.find((x) => x.nodes.some((n) => !lack.get(n)?.length))) || todo[0];
  return {
    name: c.name,
    total: items.length,
    done: items.filter((x) => x.nodes[0].state === 'done').length,
    draft: items.filter((x) => x.nodes[0].state === 'draft').length,
    next: next ? { module: next.module, titles: next.nodes.map((n) => n.title) } : null,
  };
}

const nextLine = ({ total, next }) => {
  if (!total) return '还没有流程图';
  if (!next) return '没有下一份了';
  return next.titles.length > 1 ? `下一份要先选：${next.titles.map((t) => `《${t}》`).join('或')}` : `下一份《${next.titles[0]}》`;
};
const line = (s) => `${s.name}：${s.total ? `要出 ${s.total} 份，完成 ${s.done}，有标黄 ${s.draft}；` : ''}${nextLine(s)}`;

// 面板和 Codex 的模型都读 data；标黄只给每处的位置，太多时截断。
const one = (c, text, { list, said } = {}) => {
  const waiting = caseFiles(c, INBOX).slice(0, 5).map((f) => f.name);
  const lack = lacks(c);
  const behind = new Set(misnamed(c).map((x) => x.n));
  const asking = askPeople(c);
  const always = offers(c);
  const things = kit(c);
  const removed = gone(c).map(({ module, node: { id, title, file, state } }) => ({ id, title, module, file, state }));
  const modules = c.modules.map((m) => ({ ...m, nodes: m.nodes.map((node) => {
    const { hash, on, used, yellow, refused, kinds, wrote, filled, tpl, tplPassed, tplOld, tplBase, tplKept, ...n } = node;
    const t = templateFor(c, node, things);
    const miss = lack.get(node);
    const late = due(c, { ...n, used, yellow });
    const ask = asks(c, { ...n, used });
    const confirm = confirmOf(c, node);
    return { ...n, template: t, ...(outdated(c, node, things) && { old: true }), ...(yellow.length && { yellow: yellow.length }), ...(miss === null && { unknown: true }), ...(miss && (miss.length ? { lacks: miss.join('、') } : { ready: true })), ...(late.length && { due: late }), ...(behind.has(node) && { behind: true }), ...(ask.length && { ask }), ...(asking.before(node) && { askPeople: true }), ...(confirm && { confirm }) };
  }) }));
  return {
    text: [text, line(summary(c))].filter(Boolean).join('\n'),
    data: { case: { ...summary(c), folder: where(c), files: countFiles(c), ...(waiting.length && { waiting }), notes: c.notes, scans: scanMode(), sent: sentPages(c), ...reading(c, list), ...(c.source && { source: { kind: c.source.kind, name: things.flow?.name ?? c.source.name, ...(c.source.kind === '我的' && !things.flow && { gone: true }) } }), flows: flows().map((f) => f.name), ...(asking.groups.length && { askPeople: asking.groups.map(({ key, item, people }) => ({ key, item, people })) }), ...(always.length && { offers: always.map(({ item, value }) => ({ item, value })) }), ...(removed.length && { removed }), ...(c.undo?.length && { undo: c.undo.length }), modules, ...(!modules.length && { graphs: builtinNames }) }, ...(said && { said }) },
  };
};
// 首页：全部案件，和移走的。
const home = (said, more) => {
  const { cases, broken } = loadCases();
  const list = cases.map(summary);
  const removed = removedCases().map((c) => c.name);
  const lines = [said, ...(list.length || broken.length ? [] : ['还没有案件。']), ...list.map(line), ...broken.map((b) => `${b.folder}：${b.error}`), removed.length && `已从列表移走：${removed.join('、')}`];
  return { text: lines.filter(Boolean).join('\n'), data: { cases: list, broken, removed, flowCount: flows().length, ...more } };
};
// 「我的流程」那一页，和一张流程。自带的没有 id，只能看。
function flowView(f) {
  const things = kit(f);
  const modules = f.modules.map((m) => ({ title: m.title, nodes: m.nodes.map((n) => ({ id: n.id, state: 'todo', title: n.title, conditional: n.conditional, choice: n.choice, deadline: n.deadline, template: templateFor(f, n, things) })) }));
  const nodes = modules.flatMap((m) => m.nodes);
  const templates = nodes.filter((n) => n.template.kind).length;
  const yours = f.builtin ? nodes.filter((n) => n.template.kind === '本所').length : 0;
  return { flow: true, id: f.id, ...(f.undo?.length && { undo: f.undo.length }), ...(yours && { yours }), name: f.name, stages: modules.length, nodes: nodes.length, templates, lack: nodes.length - templates, modules };
}
const flowLine = (x) => `${x.name}：${x.stages} 个阶段，${x.nodes} 个节点，${x.templates} 份模板${x.lack ? `，缺 ${x.lack} 份` : ''}${x.yours ? `，律师给它配过 ${x.yours} 份模板` : ''}`;
function library(said) {
  const brief = ({ modules, ...x }) => x;
  const [mine, builtin] = [flows(), builtinNames.map(findFlow)].map((list) => list.map(flowView).map(brief));
  const broken = brokenFlows();
  return { text: [said && `${said}。`, `我的流程：${mine.length ? '' : '还没有'}`, ...mine.map((x) => `- ${flowLine(x)}`), ...broken.map((x) => `- 读不出来，没有列进去：${x}`), '自带的：', ...builtin.map((x) => `- ${flowLine(x)}`)].filter(Boolean).join('\n'), data: { library: { mine, builtin, broken }, ...(said && { said }) } };
}
// 导出流程包：先列出会装什么、模板里认得出什么，不拦；confirm 才写。
function exportPack(what, confirm) {
  const { path, list } = (confirm ? writePack : planPack)(what);
  const line = (x) => `- ${x.builtin ? `给自带的「${x.name}」配的` : `「${x.name}」，${x.nodes} 个节点，`}${x.templates} 份模板${x.ready ? `，另外 ${x.ready} 份用自带的` : ''}${x.lost.length ? `；${x.lost.map((t) => `《${t}》`).join('')}的模板找不到了或打不开，没法带` : ''}。流程和模板里认得出的公司、律所、案号、电话等：${x.seen.length ? some(x.seen, 60) : '没有'}`;
  const none = [what.builtin && !list.some((x) => x.builtin) && '自带图还没有配过模板，这一项没有装。', what.firm && !officeNow() && '律所信息还没有填，这一项没有装。'].filter(Boolean).join('');
  const office = officeNow() && officeText(officeNow());
  const said = path && `已导出流程包：${path}`;
  const text = [said || '还没有导出。会装进去的如下，念给律师听；有这些也能导出，给别人之前请他看一眼。同意了带 confirm 再调一次。', ...list.map(line), office && (what.firm ? `律所信息：${office}` : !path && `律所信息没有带。律师要带的，加上 firm：${office}`), none, '案件的进度、文书和负责人、团队成员的信息不装。'].filter(Boolean).join('\n');
  const flows = list.filter((x) => x.id).map((x) => x.id); // 确认时照 id 再取：名称可能改过
  return { text, data: { pack: { flows, builtin: what.builtin, firm: what.firm, list, ...(office && { office }), ...(none && { none }), ...(path && { path }) }, ...(said && { said }) } };
}
const officeText = (office) => Object.entries(office).map(([key, value]) => `${OFFICE[key]} ${value}`).join('、');
// 导入流程包的第一步：包里有什么、每份模板查得怎样、和本机的差别。
function lookPack(file) {
  const { list: found, office: given, blank } = lookInto(file);
  const mine = firmInfo().name;
  const office = given && `${officeText(given)}${mine && given.name && mine !== given.name ? `。本机填的是「${mine}」，不是同一家` : ''}`;
  const list = found.map((x) => ({ ...x, templates: x.templates.map(({ got, ...t }) => ({ ...t, ...(got && { lines: briefly(got) }) })) }));
  const about = (t) => `  - 《${t.title}》${t.file}：${t.bad ?? (t.same ? '和本机的一样' : t.lines.map((l) => l.text).join('；'))}${t.ask ? `。${t.ask}，律师点头才用，take 写 ${t.key}` : ''}`;
  const text = ['还没有导入。念给律师听，他定了再带 confirm 调一次；撞上本机的，每张写进 choices；要他点头的模板，他要用的写进 take，没写的不用。',
    ...list.flatMap((x) => [`- ${x.builtin ? `给自带的「${x.name}」配的` : `「${x.name}」，${x.nodes} 个节点，`}${x.templates.length} 份模板`, ...(x.differ ? [`  本机已有「${x.local}」，差别：${differText(x.differ)}。整张换掉（旧的进回收站，在办案件的图不变，没出的用新模板），还是另起名字？`] : []), ...x.templates.map(about)]),
    office && `- 律所信息：${office}。${blank.length ? `本机还空着${blank.map((key) => OFFICE[key]).join('、')}。单独问律师采用还是不用，写进 firm；采用只填空着的，填过的不动` : '本机都填过了，不会动'}`].filter(Boolean).join('\n');
  return { text, data: { unpack: { file, ...(office && { office, blank: blank.map((key) => OFFICE[key]) }), list: list.map((x) => ({ ...x, ...(x.differ && { differ: differText(x.differ) }) })) } } };
}
const differText = (d) => [...[['more', '多了'], ['less', '少了'], ['renamed', '改了名称：'], ['marked', '阶段、期限或标记不一样：'], ['changed', '模板不一样：']].filter(([key]) => d[key].length).map(([key, label]) => `${label}${d[key].map((x) => `《${x}》`).join('')}`), ...(d.order ? ['先后顺序不一样'] : [])].join('；') || '没有，节点和模板都一样';
// 删流程以前说给律师听的。
const inUse = ({ cases, broken }) => `${cases.length ? `${cases.map((x) => `「${x}」`).join('')}还在用：图和已出的文书不变；没出的照常能出，有模板的各留一份现在的。以后它们没有来源。` : '没有案件在用。'}${broken.length ? `有 ${broken.length} 个案件打不开，在不在用看不出来，也没法替它们留模板：${broken.join('、')}。` : ''}`;
function flowPage(key, said) {
  const shut = everyCase().broken.length;
  const flow = { ...flowView(findFlow(key)), ...(shut && { shut }) };
  const about = ({ title, template: t, ...n }) => `${nodeLine({ title, ...n })}${n.deadline ? `，期限：${n.deadline}` : ''}，${t.kind ? `模板是${t.kind}的「${t.file}」` : '没有模板'}${t.lost ? `，原来的「${t.lost}」找不到了` : ''}`;
  return { text: [said && `${said}。`, `${flow.id ? '我的流程' : '自带的，不能改'}：${flowLine(flow)}`, ...flow.modules.flatMap((m) => [`# ${m.title}`, ...m.nodes.map(about)])].filter(Boolean).join('\n'), data: { flow, ...(said && { said }) } };
}
// 现在能出哪些，给模型看的。
function readyText(c) {
  const lack = [...lacks(c)];
  const [all, unknown] = [true, false].map((x) => lack.filter(([, miss]) => !!miss === x));
  const own = unknown.length && `没有判断要哪些材料的（律师自己加的；能不能出由律师定，照样能写）：${unknown.slice(0, 20).map(([n]) => `《${n.title}》`).join('')}${unknown.length > 20 ? ` 等 ${unknown.length} 份` : ''}`;
  if (!all.length) return own || '';
  const { left } = reading(c).reading;
  const names = (list) => list.map(([n]) => `《${n.title}》`).join('');
  const [can, maybe] = [false, true].map((x) => all.filter(([n, miss]) => !miss.length && !!n.conditional === x));
  const not = all.filter(([n, miss]) => miss.length && !n.conditional);
  return [
    `现在能出的（程序按文件名和开头几行认的${left ? `，还有 ${left} 个文件没看完` : ''}；律师问能出哪些时照这里答，拿不准的先打开材料核一下；律师要出没列在这里的，照样写）：${names(can) || '还没有'}`,
    maybe.length && `材料里有线索，本案有这种情形才出：${names(maybe)}`,
    not.length && `还没认出材料的${not.length > 8 ? `（共 ${not.length} 份，先列 8 份）` : ''}：\n${not.slice(0, 8).map(([n, miss]) => `- 《${n.title}》：${miss.join('、')}`).join('\n')}`,
    own,
  ].filter(Boolean).join('\n');
}
const look = (c) => [overview(c, line(summary(c))), readyText(c), garbledText(c), waitingText(c)].filter(Boolean).join('\n');

const nodeLine = (n) => {
  const marks = [n.skip && '本案不需要', n.conditional && '有这种情形才出', n.choice && `选一份：${n.choice}`, n.state === 'draft' && `标黄 ${n.yellow.length} 处`, n.state === 'done' && (n.elsewhere ? '在别处完成' : '完成'), n.maybe && '可能已办好，等律师确认', n.old && '这份是用旧模板写的'];
  return `- ${n.title}${marks.some(Boolean) ? `（${marks.filter(Boolean).join('；')}）` : ''}`;
};
const outline = (c) => [
  look(c),
  ...c.modules.flatMap((m) => [`# ${m.title}`, ...m.nodes.map(nodeLine)]),
].join('\n');

const some = (list, max = 20) => list.slice(0, max).join('、') + (list.length > max ? ` 等 ${list.length} 个` : '');

// 文件太多时，顶层的子文件夹各合成一行。
function shorten(files, max = 400) {
  const names = files.map((f) => f.name);
  if (names.length <= max) return names;
  const count = new Map();
  for (const n of names) {
    const top = n.includes('/') ? n.slice(0, n.indexOf('/') + 1) : n;
    count.set(top, (count.get(top) ?? 0) + 1);
  }
  return [...count].map(([top, n]) => (top.endsWith('/') ? `${top}（${n} 个）` : top));
}
const waitingText = (c) => {
  const files = caseFiles(c, INBOX);
  return files.length && `${INBOX} ${files.length} 个，用 import_files 的 files 分好类：\n${shorten(files).join('\n')}`;
};

function alphaText(groups) {
  const short = groups.filter((g) => g.expected !== null && g.expected !== g.tasks.length);
  return [
    short.length ? `注意，取出的数量和网页上写的不一致：${short.map((g) => `${g.title} ${g.tasks.length}/${g.expected}`).join('、')}。可能是保存时没有展开。` : `共 ${groups.length} 个任务组：`,
    ...groups.flatMap((g) => [`# ${g.title}`, ...g.tasks.map((t) => `- ${t}`)]),
  ].join('\n');
}

const templateText = (node, t) => `《${node.title}》${t.kind ? `用的是${t.kind}的模板「${t.file}」，${t.bad ? `打不开：${t.bad}` : `认出 ${t.blanks} 处要填的空`}` : '没有模板，会从头起草'}。${t.lost ? `原来用的「${t.lost}」找不到了。` : ''}${t.newer ? '自带的那份更新过，没有跟着变。' : ''}${t.old ? '已出的这份是用旧模板写的，律师要重写时 next_step 带 rewrite。' : ''}`;

// 办过的成品要以后都用：先请模型看全文、列出旧案内容，再由律师勾选清空哪些。不像成品、也没列旧内容的回空，照常换。
function askOld(c, at, { file, old, page: n }, inFlow) {
  const node = at(c);
  const { path, file: name, from, finished } = pick(c, node, file);
  if (!old && !finished) return null;
  const { why } = inFlow ? {} : atSource(c, node);
  if (why) throw new Error(why);
  const { rows, items } = oldIn(node, path, old);
  if (!items) return { text: paged(`还没有存。「${name}」像是办过的成品，要以后都用，先清掉旧案内容。把下面全文看一遍，旧案的当事人、人名、案号、法院、日期、金额、电话、地址、账号等，照原文逐样写进 old（is 写它是什么，如「联系人」），其余参数不变，再调一次。\n\n# 全文\n${rows.join('\n')}`, n) };
  const text = `还没有存。「${name}」里的旧案内容，请律师定清空哪些（面板上能勾选；打字回答的，照他说的带 clear 再调一次）：\n${items.map((x) => `- ${x.text}（${x.is}，${x.count} 处）`).join('\n')}\n清掉的地方变成要填的空，原件不动；一样都不清也能存。`;
  return templatePage(c, node, text, { past: items, file: name, from });
}
// 面板上模板那一页。
function templatePage(c, node, text, { said, ...more }) {
  const { left, ...now } = page(c, node);
  const r = c.flow ? { text, data: { flow: flowView(c), ...(said && { said }) } } : one(c, text, { said });
  return { ...r, data: { ...r.data, template: { id: node.id, title: node.title, ...now, ...(left && { left: some(left) }), ...more } } };
}

// 一次给一批模板：不带 use 只对照，带了才换。
function batch({ sources, use, match, ...args }) {
  const c = ofFlow({ ...args, use }) ? ownFlow(args.flow) : findCase(args.case);
  if (use) {
    const list = (match ?? compare(c, sources).matched).map(({ file, title, module, id }) => ({ file, at: (now) => locate(now, title, module, id).node }));
    const said = useBatch(c, sources, list, use === '以后都用');
    return c.flow ? flowPage(c.id, said) : one(findCase(c.name), `${said}。`, { said });
  }
  const { bad, others, ...found } = compare(c, sources);
  const nodes = c.modules.flatMap((m) => m.nodes.map((node) => ({ node, module: m.title })));
  // 几个阶段里同名的，才带上阶段
  const named = ({ node, module }) => ({ id: node.id, title: node.title, ...(nodes.filter((x) => x.node.title === node.title).length > 1 && { module }) });
  const show = ({ got, id, ...x }) => ({ ...x, ...(id && named(nodes.find((n) => n.node.id === id))), lines: briefly(got) });
  const groups = Object.fromEntries(Object.entries(found).map(([key, list]) => [key, list.map(show)]));
  const about = (x) => `- ${x.file}${x.title ? `：《${x.title}》${x.module ? `（阶段：${x.module}）` : ''}${x.only ? `（${x.only}）` : ''}` : ''}。${x.lines.map((l) => l.text).join('；')}`;
  const part = (title, list, line = about) => list.length && `${title}\n${list.map(line).join('\n')}`;
  const text = [
    '还没有换。念给律师听，他答应了再带 use 调一次；不带 match 只换「对上的」，要改、要添的，match 写全要换的每一份。',
    part('对上的：', groups.matched), part('拿不准，猜的是（律师点头才算）：', groups.unsure), part('没对上：', groups.none),
    part('像是办过的成品，不自动用；要以后都用的，单独换那一份，先清旧案内容：', groups.finished),
    part('用不了的：', bad, (x) => `- ${x.file}：${x.why}`), others && `另有 ${others} 个不是 Word，没有看。`,
  ].filter(Boolean).join('\n');
  const { data } = c.flow ? { data: { flow: flowView(c) } } : one(c, text);
  const always = !!c.flow || nodes.some(({ node }) => !atSource(c, node).why);
  return { text, data: { ...data, batch: { sources, nodes: nodes.map(named), ...groups, bad, others, always } } };
}

// 检查结果一行一句，warn 是要律师看一眼的。面板和对话里说的一样。
const checkLines = ({ blanks, finished, left }) => [
  { text: '能打开' },
  blanks ? { text: `认出 ${blanks} 处要填的空` } : { text: '没认出要填的空，这可能不是空白模板，仍然能用', warn: true },
  finished && { text: '这像是办过的文书：空很少，具体的日期、金额、案号很多', warn: true },
  left.length ? { text: `留着别的案件的内容，出文书时会清掉或标黄：${some(left)}`, warn: true } : { text: '没有看到别的案件的内容' },
].filter(Boolean);

const briefly = (got) => checkLines(got).filter((l) => l.warn || /空/.test(l.text));

// 改的是案件还是我的流程，只能说一样：都给了，不知道律师要改哪边。
function ofFlow({ flow, case: name, use: where }) {
  if (flow === undefined) return false;
  if (name !== undefined) throw new Error('case 和 flow 只能给一个：改这个案件给 case，改我的流程给 flow');
  if (where === '本案') throw new Error('在我的流程里换模板，用它的案件都跟着变，没有只用在本案。律师只要改一个案件的，给 case');
  return true;
}
// 按名称找节点；面板给 id。
function locate(c, title, module, id) {
  if (id) {
    const m = c.modules.find((x) => x.nodes.some((n) => n.id === id));
    if (!m) throw new Error('这个节点已经不在图上了');
    return { m, node: m.nodes.find((n) => n.id === id) };
  }
  const want = nfc(title);
  const hits = c.modules.filter((m) => !module || m.title === nfc(module)).flatMap((m) => m.nodes.filter((n) => n.title === want).map((node) => ({ m, node })));
  if (!hits.length) throw new Error(`图里没有《${want}》。有这些，用户说的多半是其中一份：${c.modules.flatMap((m) => m.nodes.map((n) => `《${n.title}》`)).join('')}`);
  if (hits.length > 1 && !module) throw new Error(`几个阶段里都有《${want}》，请带 module：${hits.map((h) => h.m.title).join('、')}`);
  return hits[0];
}

// 模型说哪个文件是图上哪一份的成品。先分好类再认，没挪成的不认，免得认到材料里另一份同名的。
function recognize(c, files) {
  const done = { paths: [], failed: [], count: 0 };
  const waiting = caseFiles(c, INBOX).map((f) => nfc(f.name));
  updateCase(c.name, (now) => {
    for (const f of files.filter((x) => x.node)) {
      try {
        if (f.kind !== '材料') throw new Error(`${f.path} 归在${f.kind}，不能当成品`);
        if (waiting.includes(nfc(f.path).replaceAll('\\', '/').replace(/^待分类\//, ''))) throw new Error(`${f.path} 没有分好`);
        if (!now.modules.length) throw new Error('还没有流程图，先载入');
        const { m, node } = locate(now, f.node, f.module);
        propose(now, m, node, f);
        done.paths.push(f.path);
        done.count++;
      } catch (e) {
        done.failed.push(e.message);
      }
    }
  });
  return done;
}

const text = (description) => ({ type: 'string', description });
const flag = (description) => ({ type: 'boolean', description });
const flowName = text('改我的流程时给，流程名称；这时不给 case');
const oldItem = { type: 'object', properties: { text: text('照原文一字不差抄，只抄值本身'), is: text('是什么，如「债务人名称」「联系人」；清掉后写成【联系人】') }, required: ['text'] };
const caseName = text('案件名称，可只写一部分');
const basis = text('这段话的依据：「依据：名称」或文件路径（要是已核对的或 values 里的，值写在这段话里）、法条（如《企业破产法》第二十五条）或「律师：原话」。自己拟的不写；取料时说了可以写「通行做法」的才写它');
const person = { type: 'object', properties: { name: text('姓名'), phone: text('电话') }, required: ['name'] };
const marks = {
  conditional: flag('有这种情形才出'),
  choice: text('几份里选一份：同一阶段里同组的写同一个组名'),
  deadline: text('法定期限的原文和出处，不计算日期'),
};

const tools = {
  progress: {
    title: '律师工作台', // Codex 侧边栏和右侧栏的入口用它当名字
    description: '打开案件进度面板。不给 case 就列出全部案件。面板已列明，不用再复述。只在用户要看进度或打开工作台时调用：每次调用都会多开一个面板，而已打开的会自己更新。自己要了解进度时用 case_overview。',
    properties: { case: caseName, files: flag('面板点开文件清单时用') },
    required: [],
    readOnly: true,
    icons: [{ src: `data:image/svg+xml;base64,${Buffer.from(ICON).toString('base64')}`, mimeType: 'image/svg+xml', sizes: ['any'] }],
    // 只有它带界面：面板会自己刷新，其余工具不必每次再弹一张。
    // 不打字的入口：global 在 Codex 左侧边栏，thread 在对话的右侧栏。
    // preferredModelDisplayMode 让模型调用时直接在右侧打开，Codex 只从工具上读它。
    _meta: {
      ui: { resourceUri: CARD },
      'ui/resourceUri': CARD,
      'openai/ui': { entrypoints: [{ type: 'global' }, { type: 'thread' }], preferredModelDisplayMode: 'fullscreen' },
    },
    run(args) {
      if (args.case) {
        const { c, said } = catchUp(args.case);
        start(c);
        return one(c, [said, outline(c)].filter(Boolean).join('\n'), { list: args.files, said });
      }
      return home();
    },
  },
  new_case: {
    title: '新建案件',
    description: '新建案件，每个案件是本机的一个文件夹。文件夹里已有案件时，把它加回列表。律师要移走、找回或删除案件时给 list。只说「删掉」、没说文件怎么办的，先问他是只从列表移走，还是连文件完全删除；不要用别的办法删文件。',
    properties: {
      name: text('案件名称'), folder: text('用哪个文件夹，完整路径。用户没指定就不给，会建在用户目录的「律师工作台」里'),
      list: { type: 'string', enum: ['移走', '找回', '完全删除'], description: '律师说了才给，这时 name 要写全。移走：不再列出，文件不动，随时能找回；打不开的案件另给 folder。完全删除：连文件放进回收站，要调两次，见 confirm' },
      confirm: text('完全删除时，第一次不给，会列出要删什么和一个 code；念给律师听，他答应了，再带上这个 code 调一次'),
    },
    required: ['name'],
    run(args) {
      if (args.list === '移走') {
        removeCase(args.name, args.folder);
        return home(`已把「${args.name}」从列表移走，文件都没有动，随时能找回。`);
      }
      if (args.list === '找回') {
        restoreCase(args.name);
        return home(`已找回「${args.name}」。`);
      }
      if (args.list === '完全删除') {
        const { code, name, folder, items, rest, count } = deleteCase(args.name, args.confirm);
        const kept = rest.length ? `文件夹里另有 ${rest.length} 样不是工作台的，留着不动：${some(rest, 5)}。` : '';
        if (args.confirm) return home(`「${name}」已放进回收站。${kept}`);
        const what = [Object.entries(count).map(([kind, n]) => `${kind} ${n} 个`).join('、'), '进度记录'].filter(Boolean).join('，和');
        return home(`还没有删。会把「${name}」放进回收站：${what}（${items.join('、')}）${where({ folder }) && `，在 ${where({ folder })}`}。${kept}律师答应后，带 confirm: ${code} 再调一次。`,
          { doomed: { name, folder: where({ folder }), what, rest: some(rest, 5), code } });
      }
      const { case: c, opened } = createCase(args.name, args.folder);
      return one(findCase(c.name), `${opened ? '已加回列表' : '已新建'}${where(c) && `：${where(c)}`}`);
    },
  },
  import_files: {
    title: '导入材料',
    description: '把文件加进案件，分三类：材料（本案的证据、裁定、申报等）、模板（空白文书）、指引（手册、规则、办案指南）。' +
      '给 sources，新文件会先复制进「待分类」并列出来；接着只给 files 分类，「待分类」里有什么 case_overview 也会列。按文件名和内容自己分，拿不准的才问用户。除了把乱码的文件名改回来，不改名；不动原件。' +
      '案件可能已经办到一半：有图时，看材料里哪些是图上某一份已经办好的成品（写完的 Word、盖了章的 PDF 或扫描件），在 files 里带 node 报上来，已分好类的也能报。空白模板不算；法院、别人出的同名文件不算。同一份有几个版本的都报。报上来的只是候选，律师确认了才算完成。' +
      '用户要检查新文件时，sources 和 files 都不给，会看以前导入过的文件夹和案件文件夹。用户拖进对话的文件，用消息里写的完整路径。',
    properties: {
      case: caseName,
      sources: { type: 'array', items: { type: 'string' }, description: '来源的完整路径：一个文件夹，或一个、几个文件；.zip 直接给，不用先解压' },
      files: {
        type: 'array',
        description: '每项的 path 照「待分类」列出的写。可以写子文件夹，里面的都归这一类；单独写出的文件优先。「.」是全部',
        items: { type: 'object', properties: { path: text('「待分类」里的路径；带 node 时也可以是「材料」里的'), kind: { type: 'string', enum: KINDS },
          node: text('这个文件是图上哪一份的成品，写节点名称。只能指一个文件'), module: text('几个阶段里有同名节点时才给'),
          note: text('带 node 时给，一句话说明看到了什么，如「已盖章」「第三条没写完」'), unsure: flag('带 node 但拿不准') }, required: ['path', 'kind'] },
      },
      accept: flag('律师看过、说认出的成品全部对时才给 true。只确认没有疑问的那些'),
    },
    required: ['case'],
    run(args) {
      const c = findCase(args.case);
      const [sources, files] = [args.sources ?? [], args.files ?? []];
      const names = repairNames(c); // 先改名，后面分类、查重才对得上
      const got = sources.length || (!files.length && !args.accept) ? importFiles(c, sources) : null;
      const keep = () => files.some((f) => f.kind === '模板') && updateCase(c.name, adopt);
      keep(); // 已经对上的先记住，不被新来的同名文件换掉
      const sorted = files.length ? sortFiles(c, files) : null;
      keep();
      const found = files.some((f) => f.node) ? recognize(c, files) : null;
      if (found && sorted) sorted.missing = sorted.missing.filter((path) => !found.paths.includes(path));
      const taken = args.accept ? updateCase(c.name, claimAll) : null;
      const changed = [...(got?.changed ?? []), ...(sorted?.clash ?? [])];
      const failed = [...(got?.failed ?? []), ...(sorted?.failed ?? [])];
      const cut = [...names.cut, ...(got?.cut ?? [])];
      const unpacked = got?.fixed || (names.moved.length && !sources.some((s) => /\.zip["']?\s*$/i.test(s)));
      const problems = [
        unpacked && '有些文件名是解压时弄乱的，已改回来。但 Windows 自带的解压遇到这种压缩包会漏掉一些文件，也不提示，所以可能少了文件。请把原来的压缩包（.zip）直接导入一次，只会补进缺的。',
        cut.length && `这几个名字解压时缺了字，留着 _，要补全就把原来的压缩包（.zip）再导入一次：${some(cut)}。`,
        names.stuck.length && `这几个乱码的文件名没有改：${some(names.stuck)}。`,
        changed.length && `和案件里同名但内容不同，没有覆盖：${some(changed)}。`,
        found?.failed.length && `没有认成：${some(found.failed)}。`,
        taken?.failed.length && `没有确认成：${some(taken.failed)}。`,
        failed.length && `没有成功：${some(failed)}。`,
      ].filter(Boolean);
      const { text, data } = one(findCase(c.name), [
        names.moved.length && `${names.moved.length} 个乱码的文件名已改回来，记下的出处也跟着改了。`,
        got && (got.added ? `新加进 ${got.added} 个文件，先放在「${INBOX}」。` : '没有新文件。'),
        sources.length && got.same && `${got.same} 个已经在案件里，跳过。`,
        got?.left && `还有 ${got.left} 个没复制完，照样再调一次会接着复制。`,
        sorted && `已分类：${KINDS.map((k) => `${k} ${sorted.moved[k]}`).join('，')}。`,
        found?.count && `认出 ${found.count} 个可能是已办好的成品，还没有算完成。请律师在面板上点一下，或直接回答对不对；不要替律师确认。`,
        taken && `律师确认了 ${taken.titles.length} 份，已算完成${taken.titles.length ? `：${taken.titles.map((x) => `《${x}》`).join('')}` : ''}。`,
        sorted?.missing.length && `「${INBOX}」里没有：${some(sorted.missing)}。可能已经分好了。`,
        ...problems,
        found && pendingText(findCase(c.name)),
        waitingText(c),
      ].filter(Boolean).join('\n'));
      start(findCase(c.name));
      return { text, data: { ...data, ...(got && { imported: { added: got.added, left: got.left, problems } }), ...(taken && { said: [`已确认 ${taken.titles.length} 份`, ...taken.failed].join('；') }) } };
    },
  },
  read_file: {
    title: '读材料',
    description: '读案件里的 Word、Excel、PDF、文本；扫描件和照片会给出图片，用本地识别时给认出的字。只给 case 就列出全部文件。' +
      '找某个说法时给 find，一次写几种说法，会搜遍材料、指引和已出的文书。读已出的文书，末尾列着每个值的依据。给阿尔法平台保存的流程网页的完整路径，会取出任务组和任务（网页很大且有个人信息，不要直接打开）。',
    properties: {
      case: caseName,
      path: text('列出的文件路径，如 材料/裁定书.pdf；改以前的文书写「文书/旧版」列出来再挑；或阿尔法网页的完整路径'),
      find: { type: 'array', items: { type: 'string' }, description: '要找的几种说法，不计空格' },
      page: { type: 'integer', description: '接着读下一页时给' },
    },
    required: [],
    readOnly: true,
    async run(args) {
      if (args.path && !args.case) return { text: alphaText(readAlpha(args.path)) };
      const c = findCase(args.case);
      if (args.find?.length) return { text: paged(await search(c, args.find), args.page) };
      if (args.path?.replace(/[\\/]+$/, '').replace('\\', '/') === OLD) return { text: oldDocs(c).map((f) => f.name).join('\n') || '还没有旧版。' };
      const path = args.path && caseFile(c, args.path);
      const doc = path && docsOf(c).find(({ n }) => join(c.folder, ...n.file.split('/')) === path);
      if (doc) return { text: paged(readDoc(c, doc.n), args.page) };
      if (path) return { content: await readContent(path, args.page, ocrFor(c)) };
      return { text: [...[...allFiles(c), ...waitingFiles(c)].map((f) => f.name), ...docsOf(c).map(({ n }) => n.file)].join('\n') || '案件里还没有文件。' };
    },
  },
  load_graph: {
    title: '载入流程图',
    description: '给案件载入流程图。用现成的图给 graph；没有合适的，就按用户的描述、手册指南、空白模板或阿尔法流程写 modules。两个都不给，就列出现成的图。' +
      '一个节点就是一份文书，按办理顺序排。不产出文书的任务不建节点，另外列给用户看。',
    properties: {
      case: caseName,
      graph: text('现成的图的名称'),
      modules: {
        type: 'array',
        items: {
          type: 'object',
          properties: {
            title: text('阶段名称'),
            nodes: {
              type: 'array',
              items: { type: 'object', properties: { title: text('文书名称'), ...marks }, required: ['title'] },
            },
          },
          required: ['title', 'nodes'],
        },
      },
      replace: flag('用户同意把对不上的放进「已移除」才给 true'),
    },
    required: ['case'],
    run(args) {
      const graphs = [...builtinNames, ...flows().map((f) => f.name)];
      if (!args.graph && !args.modules) return { text: `现成的图：${graphs.join('、')}`, data: { graphs } };
      if (args.graph && args.modules) throw new Error('graph 和 modules 只给一个');
      const { modules, source } = args.graph ? readGraph(args.graph) : { modules: checkModules(args.modules.map((m) => ({ ...m, nodes: (m?.nodes ?? []).map(({ id, doc, kinds, ...n }) => n) }))) };
      if (!modules.some((m) => m.nodes.length)) throw new Error('图里没有节点');
      return updateCase(args.case, (c) => {
        if (c.modules.length) keepOld(c);
        const said = loadGraph(c, modules, { source, agreed: args.replace });
        return one(c, `已载入 ${c.modules.length} 个阶段、${c.modules.reduce((sum, m) => sum + m.nodes.length, 0)} 个节点。${countFiles(c).材料 ? '材料里可能有图上某一份已办好的成品，用 import_files 的 files 带 node 报上来，请律师确认。' : ''}`, { said: said.join('；') });
      });
    },
  },
  edit_node: {
    title: '编辑流程',
    description: '改案件的流程图，或直接改一张我的流程（给 flow，不给 case；在办的案件的图不变，没有进度、已移除这些），一次一处：加、删一个节点，恢复「已移除」的（restore），或改它的名称（name）、位置（move、first、after）、所在阶段（to）、标记和期限（去掉给 false 或空串）。不给 title 就是改阶段本身：加、删、改名、挪位置。删以前先不带 confirm 调一次，把回的话说给律师听。名称和自带文书完全一样的，自动用自带的模板。写好的 Word 跟着改文件名、换文件夹，内容不动。律师说某一份已经办好，给 state: done，有文件的带 file；认错了、要重新写，给 state: todo。',
    properties: {
      case: caseName, flow: flowName,
      action: { type: 'string', enum: ['add', 'remove', 'set', 'restore', 'undo', 'reset'], description: 'undo 撤销图的上一步改动（最多 20 步，进度和 Word 内容不归它管）；reset 恢复成来源那张图的样子，也能撤' },
      module: text('阶段名称'),
      title: text('节点名称，即文书名称；改阶段本身时不给'),
      id: text('只由面板给'),
      name: text('set 时给，改成什么名称；原来的模板、所需信息和进度都跟着'),
      to: text('set 节点时给，挪到哪个阶段，不给 first、after 就放在末尾'),
      move: { type: 'string', enum: ['up', 'down'], description: 'set 时给，上移或下移一位' },
      first: flag('放在最前面'),
      after: text('放在哪一个后面：节点写节点名称，阶段写阶段名称。加的时候 first、after 都不给就是末尾'),
      confirm: flag('删除时，律师听过会怎样、同意了才给 true'),
      old: text('只由面板给'),
      reuse: flag('加的节点和「已移除」里的同名时给：true 接上原来那份，false 另起一份新的'),
      ...marks,
      skip: flag('本案不需要'),
      state: { type: 'string', enum: ['todo', 'done'], description: 'done：律师说这份已经办好，律师说了才给。todo：改回未出，或律师说认出的不对；下次从空白模板重新写，已有的文件留着' },
      file: text('state 是 done 时，成品是「材料」里的哪个文件；会复制进「文书」，原来的不动。没有文件的不给，记为在别处完成'),
    },
    required: ['action'],
    run(args) {
      if (ofFlow(args)) return flowPage(args.flow, changeFlow(args.flow, (f) => edit(f, args)));
      return updateCase(args.case, (c) => {
        const said = edit(c, args);
        return one(c, `${said}。`, { said });
      });
    },
  },
  case_overview: {
    title: '案件总览',
    description: '读一个案件的总览：进度、已出的文书和标黄处、等律师定的事、律师定过的和交代过的要求。新对话接手案件时先调它，核对文书是否出好也用它。律师只说「接着办」「继续」的，先汇报进度、标黄项和等律师定的事，再问要不要写下一份，不要直接写。' +
      '几处说法不一致、律师定下以哪个为准时给 decide，程序会把还黄着的 Word 改好；律师提出以后都要照办的要求时给 note。只记律师说的。律师要换扫描件的读法时给 scans，全部案件都照它。',
    properties: {
      case: caseName,
      decide: { type: 'array', items: { type: 'object', properties: { name: text('名称，照「等律师定的」里的写'), value: text('律师定的值'), several: flag('律师说这几个都对、本来就不止一个（如几名职工）时给 true，不给 value'), only: flag('几个都写在文书里，律师又明说只该有一个时给 true') }, required: ['name'] } },
      people: { type: 'object', description: '律师答「本案沿用这几位吗」：只记在这个案件里，问到的几项都写；不用谁就不写谁，一位都不用写空名单', properties: { lead: { type: 'array', items: person, description: '负责人，一位' }, members: { type: 'array', items: person, description: '团队成员' }, contacts: { type: 'array', items: person, description: '联系人' } } },
      always: { type: 'array', description: '律师答「以后的案件都用这个吗」。item 照总览里的写', items: { type: 'object', properties: { item: text('哪一项'), use: flag('以后都用是 true，只用在本案是 false') }, required: ['item', 'use'] } },
      note: text('律师的要求，一句话'),
      forget: text('律师取消某条要求时，写那条里的几个字'),
      scans: { type: 'string', enum: SCAN_MODES, description: '扫描件和照片怎么读。本地优先：先在本机识别，认不清的页才由模型看图；只用本地：工作台不给图片，你也不要用别的办法看图' },
    },
    required: ['case'],
    run(args) {
      if (args.scans) setScanMode(args.scans);
      const { said: renamed } = catchUp(args.case);
      let said = [];
      const c = !args.decide?.length && !args.people && !args.always?.length && !args.note && !args.forget ? findCase(args.case) : updateCase(args.case, (now) => {
        if (args.decide?.length) said = decide(now, args.decide);
        if (args.people) setPeople(now, args.people);
        if (args.note) addNote(now, args.note);
        if (args.forget) dropNote(now, args.forget);
        if (args.always?.length) answerOffers(now, args.always); // 会改律所信息，放最后
      });
      const now = findCase((c ?? findCase(args.case)).name);
      if (renamed) said.unshift(renamed);
      return { text: [...said, look(now)].join('\n'), data: one(now, '', { said: said.join('；') }).data };
    },
  },
  firm_info: {
    title: '律所信息',
    description: '看或改律师所在律所的信息，全部案件共用，只有一套：出文书时律所名称、地址、电话、邮编直接用，人（负责人、团队成员、联系人）每个案件第一次用到时先问律师；在文书的依据里叫管理人机构（强制清算叫清算组机构）、律所地址、律所电话、律所邮编。不给参数就是看。只记律师说的，只给要改的几项；空串、空名单是清空。某个案件另有写法的，不改这里，用 case_overview 的 decide 照这些名称记。',
    properties: {
      name: text('律所名称，写全称'), address: text('地址'), phone: text('电话'), postcode: text('邮编'),
      lead: { ...person, description: '负责人' },
      members: { type: 'array', items: person, description: '团队成员，给了就整份换掉' },
      contacts: { type: 'array', items: person, description: '联系人，给了就整份换掉' },
    },
    required: [],
    run(args) {
      if (Object.keys(args).length) setFirmInfo(args);
      const firm = firmInfo();
      const lines = Object.entries({ 律所名称: firm.name, 地址: firm.address, 电话: firm.phone, 邮编: firm.postcode, 负责人: peopleText(firm.lead), 团队成员: peopleText(firm.members), 联系人: peopleText(firm.contacts) });
      return { text: lines.map(([k, v]) => `${k}：${v || '没填'}`).join('\n'), data: { firm } };
    },
  },
  my_flow: {
    title: '我的流程',
    description: '律师自己的流程图，连同每个节点的模板，以后的案件用 load_graph 选用。不给 action 就是列出，再给 flow 就是看那一张。save_as 把这个案件现在的图另存一张；save_back 存回来源那张，原来的留底。进度、当事人、案号不带。new 新建一张空白的，再用 edit_node、template 带 flow 改；rename 给 flow 改名；copy 把 flow 连同模板复制一张，自带的也能复制，复制出来的就能改；delete 把流程放进回收站，在用它的案件各留一份模板，照常能出；open_folder 打开放流程的文件夹。export 把几张流程（flows）、给自带图配的模板（builtin）合成一个流程包文件，给别的电脑用；open_exports 打开放流程包的文件夹；import 导入别人给的流程包（file）。要带上本案的模板、要覆盖、要删、要导出、要导入的，第一次只列出会怎样；念给律师听，答应了再带 confirm 调一次。',
    properties: {
      action: { type: 'string', enum: ['save_as', 'save_back', 'new', 'rename', 'copy', 'delete', 'open_folder', 'export', 'open_exports', 'import'] },
      file: text('import 的 .流程包 文件，完整路径'),
      choices: { type: 'array', items: { type: 'object', properties: { flow: text('包里的流程名称'), way: { type: 'string', enum: ['整张换掉', '另起名字', '不导入'] }, name: text('另起的名字') }, required: ['flow', 'way'] }, description: 'import 时撞上本机同名的，律师定的怎么办' },
      take: { type: 'array', items: { type: 'string' }, description: 'import 时列出来要律师点头的那几份模板里，他要用的，写列出的编号' },
      case: text('save_as、save_back 时给，案件名称'),
      flow: text('流程名称，我的或自带的'),
      name: text('save_as、new、rename、copy 的新名称，写案件类型，不写当事人。copy 可以不给'),
      carry: { type: 'array', items: { type: 'string' }, description: '带哪几份本案的模板，写列出的文书名称。不给就是列出的都带，像办过的成品的、打不开的除外' },
      flows: { type: 'array', items: { type: 'string' }, description: 'export 装哪几张我的流程，写名称' },
      builtin: flag('export 时连「给自带图配的模板」一起装，只有换过的那几份'),
      firm: flag('export 时带上律所名称、地址、电话、邮编，律师说要带才给；import 时包里带着的采用（true）还是不用（false），单独问律师'),
      replace: flag('已有同名的，律师明说要覆盖才给'),
      confirm: flag('律师听过会怎样、同意了才给 true'),
    },
    required: [],
    async run(args) {
      if (!args.action) return args.flow === undefined ? library() : flowPage(args.flow);
      if (['open_folder', 'open_exports'].includes(args.action)) {
        const [folder, said] = args.action === 'open_folder' ? [flowsFolder(), '已打开放「我的流程」的文件夹'] : [EXPORTS, '已打开放流程包的文件夹'];
        if (!existsSync(folder)) throw new Error('还没有导出过流程包');
        await openFile(folder, folder);
        return { text: said, data: { said } };
      }
      if (args.action === 'import') return args.confirm ? library(importPack(args.file, args)) : lookPack(args.file);
      if (args.action === 'export') return exportPack({ flows: [args.flows ?? args.flow ?? []].flat(), builtin: args.builtin, firm: args.firm }, args.confirm);
      if (['save_as', 'new', 'rename'].includes(args.action) && args.name === undefined) throw new Error('给个名称');
      if (['new', 'rename', 'copy'].includes(args.action)) {
        const { id, said, again } = args.action === 'new' ? createFlow(args.name) : args.action === 'copy' ? copyFlow(args.flow, args.name) : renameFlow(args.flow, args.name);
        return again ? library(said) : flowPage(id, said); // 复制完回清单：留在副本那一页，再点一下就成了副本的副本
      }
      if (args.action === 'delete') {
        if (args.confirm) return library(deleteFlow(args.flow));
        const doomed = `会放进回收站。${inUse(usersOf(args.flow))}`;
        const r = flowPage(args.flow, `还没有删。「${findFlow(args.flow).name}」${doomed}律师答应后，带 confirm 再调一次`);
        return { text: r.text, data: { flow: { ...r.data.flow, doomed } } };
      }
      const to = { replace: args.replace, ...(args.action === 'save_as' && { name: args.name }) };
      const c = findCase(args.case);
      const { flow, name, carry } = planSave(c, to);
      if (!args.confirm && (flow || carry.length)) {
        const said = [flow && `会覆盖我的流程「${name}」，原来那版留底，用它的其他案件以后出文书也用新的模板`, carry.length && `会带上这几份本案的模板：${carry.map((x) => `《${x.title}》${x.file}${x.doubt ? `（${x.doubt}，没说要带就不带）` : ''}`).join('、')}`].filter(Boolean).join('。');
        const r = one(c, `还没有存。${said}。律师答应后，带 confirm 再调一次。`);
        return { ...r, data: { ...r.data, save: { action: args.action, name, carry, replace: !!flow } } };
      }
      const said = save(c.name, { ...to, carry: args.carry });
      return one(findCase(c.name), `${said}。`, { said });
    },
  },
  template: {
    title: '空白模板',
    description: '看某一份文书用哪份空白模板，或换掉它。只给 title 就是看：自带的、我的流程的、本所的（给自带图配的）、本案的，还是没有模板、从头起草；认出几处要填的空。给 file 是检查一份 Word 能不能当模板，还不换；律师说了换才带 use。办过的成品要「以后都用」的，先清旧案内容：带 use 调一次看全文，再带 old 列出旧内容，律师定了清空哪些，带 clear 才存。一次给一批的用 sources。已出的文书不会变。律师要打开模板，用 open_document 带 template。',
    properties: {
      case: caseName, flow: flowName, title: text('文书名称'), module: text('阶段名称，几个阶段里有同名文书时才给'), id: text('只由面板给'),
      file: text('一份 .docx：本案「模板」里的文件名，或电脑上的完整路径。不用改文件名'),
      use: { type: 'string', enum: ['本案', '以后都用'], description: '换上 file 这一份。本案：只用在这个案件；以后都用：写进来源那张流程，用它的案件还没出的也跟着换。律师没说以后都用，就是本案。给 flow 的只有以后都用' },
      sources: { type: 'array', items: { type: 'string' }, description: '律师一次给了一批模板：几个文件、一个文件夹或 .zip 的完整路径。这时不给 title、file；先不带 use 看对到哪几份' },
      match: { type: 'array', items: { type: 'object', properties: { file: text('照列出的写'), title: text('给哪份文书用'), module: text('阶段名称，几个阶段里有同名文书时才给'), id: text('只由面板给') }, required: ['file'] }, description: '给了 sources 时，律师定的：哪个文件给哪份文书用' },
      copy: flag('把自带的那份复制成自己的，律师在 Word 里改；用在哪看 use'),
      old: { type: 'array', items: oldItem, description: '你在办过的成品里看出来的旧案内容，一样一条：当事人、人名、案号、法院、日期、金额、电话、地址、账号等' },
      clear: { type: 'array', items: oldItem, description: '律师定了要清空的那几样，照列出的写；一样都不清给空列表' },
      page: { type: 'integer', description: '全文没完时，接着读下一页' },
      back: { type: 'string', enum: ['上一份', '来源'], description: '换回上一份，或换回来源里的那份（我的流程的或自带的）。结果里带 always 的，用这张流程的案件都跟着变，先告诉律师' },
    },
    required: [],
    run(args) {
      if (args.sources) return batch(args);
      const at = (c) => locate(c, args.title, args.module, args.id).node;
      if (args.use && !args.file && !args.copy) throw new Error('要换成哪一份，给 file');
      const inFlow = ofFlow(args);
      if (args.clear && !args.use) throw new Error('清空旧内容是为了存下来，要一起给 use');
      const asking = args.file && !args.clear && (args.old || args.use === '以后都用') && askOld(inFlow ? findFlow(args.flow) : findCase(args.case), at, args, inFlow);
      if (asking) return asking;
      const change = args.use || args.copy || args.back;
      const changed = change && (inFlow ? changeFlowTemplates(args.flow, [{ ...args, at }]) : changeTemplate(args.case, at, args));
      const c = inFlow ? findFlow(args.flow) : findCase(args.case);
      const node = at(c);
      const said = changed && `${changed}${node.state === 'todo' || inFlow ? '' : '。已出的那份没有动'}`;
      const now = page(c, node);
      const picked = args.file && pick(c, node, args.file);
      const check = picked && { file: picked.file, from: picked.from, lines: checkLines(picked), ...(picked.finished && { finished: true }) };
      const text = [said ? `${said}。` : !check && templateText(node, now), check && `「${check.file}」${check.lines.map((x) => x.text).join('；')}。${now.only ? `${now.only}。` : ''}`].filter(Boolean).join('\n');
      return templatePage(c, node, text, { said, ...(check && !args.use && { check }) });
    },
  },
  next_step: {
    title: '取料写文书',
    description: '写一份文书之前调用，给出底稿清单、规矩、已核对的信息和文件列表，写好后用 write_document 交。不给 title 就是图上的下一份；律师点名哪份就给哪份，前面的没出也能写；给已出的文书就是改它。' +
      '由写文书的子 agent 来调；主对话只派子 agent，派不了才自己调。',
    properties: {
      case: caseName,
      title: text('文书名称；几份里选一份时，填用户选的那份'),
      module: text('阶段名称，几个阶段里有同名文书时才给'),
      template: text('案件「模板」里的文件，没有自动对上时才给'),
      rewrite: flag('律师要用新模板重写已出的这一份时给 true：旧的留底，旧那份里的值带过来'),
      page: { type: 'integer', description: '接着读下一页时给' },
    },
    required: ['case'],
    readOnly: true,
    async run(args) {
      const c = findCase(args.case);
      if (!c.modules.length) throw new Error('还没有流程图，先载入流程图');
      const { next } = summary(c);
      if (!args.title && !next) return { text: '没有要出的文书了。' };
      if (!args.title && next.titles.length > 1) return { text: `这几份只出一份，请用户选好再带 title 调用：${next.titles.map((x) => `《${x}》`).join('')}` };
      const { m, node } = locate(c, args.title ?? next.titles[0], args.module ?? (args.title ? undefined : next.module));
      return { text: await brief(c, m, node, args) };
    },
  },
  write_document: {
    title: '写出文书',
    description: '把写好的改动落成 Word。位置都照 next_step 给的清单，不合法就一处都不写、说明原因，改好再交。',
    properties: {
      case: caseName,
      title: text('文书名称'),
      module: text('阶段名称，几个阶段里有同名文书时才给'),
      base: text('next_step 给的 base，原样写'),
      values: {
        type: 'array',
        description: '这次新查到、写进正文的值，一个值一条。名单一项一条，name 相同。同一件事说法不一致的各写一条，name 相同；本来就有几个的（几名职工各自的工资），name 写清是哪一个的',
        items: {
          type: 'object',
          properties: {
            name: text('名称，清单里有的照清单；没有的写清是谁的什么，如「承办人电话」'), value: text('值本身，照正文的写法，不缩写，不写整段话'),
            source: text('案件里的文件路径加页码，或「律师：原话」'), quote: text('那份文件里包含这个值的一句原文，一字不差'),
            yields: flag('法院文书另有说法，这一条不采用'),
          },
          required: ['name', 'value', 'source', 'quote'],
        },
      },
      missing: {
        type: 'array',
        description: '「还要用到」里没找到或不适用的，每项一条',
        items: { type: 'object', properties: { name: text('名称'), tried: text('查过哪几种说法，或为什么不适用') }, required: ['name', 'tried'] },
      },
      edits: {
        type: 'array',
        description: '有底稿时给。fill 填占位或空格子；replace 把 old 换成 text（空串是删掉）；delete 删整段；highlight、unhighlight 标黄、去黄（可用 old 指一句）；' +
          'insert 在这一段后面加一段 text；insert_row 在这一行后面照样加 rows；delete_row 删这一行；leave 空格子、留给别人手写的横线和日期不标黄',
        items: {
          type: 'object',
          properties: {
            op: { type: 'string', enum: ['fill', 'replace', 'delete', 'highlight', 'unhighlight', 'insert', 'insert_row', 'delete_row', 'leave'] },
            at: text('p3，或占位 p3#2；leave 可写 p20-p25'),
            old: text('原文，在这一段里只出现一次'),
            text: text('写进去的字'),
            rows: { type: 'array', items: { type: 'array', items: { type: 'string' } } },
            before: flag('插在前面'),
            highlight: flag('写了但没把握，标黄'),
            basis,
            asked: text('改已出的文书时，律师点名要改这里的原话；或「自查：错在哪」'),
          },
          required: ['op', 'at'],
        },
      },
      draft: {
        type: 'array',
        description: '没有模板、从头起草时给，一段一条',
        items: { type: 'object', properties: { style: { type: 'string', enum: STYLES }, text: text('一段文字'), basis }, required: ['text'] },
      },
    },
    required: ['case', 'title', 'base'],
    async run(args) {
      const before = findCase(args.case);
      const checked = await weigh(before, locate(before, args.title, args.module).node, args.values);
      let done;
      updateCase(args.case, (c) => {
        const { m, node } = locate(c, args.title, args.module);
        done = writeDocument(c, m, node, args, checked);
      });
      const c = findCase(args.case);
      const { node } = locate(c, args.title, args.module);
      teach(c, node);
      const ask = asks(c, node);
      const say = (list) => list.map((e) => `- ${e.name}：${e.value}（${e.source}）${e.why ? `，${e.why}` : ''}`).join('\n');
      return {
        text: [
          `已写好《${node.title}》：${done.path}`,
          node.yellow.length ? `标黄 ${node.yellow.length} 处：\n${node.yellow.map((y) => `- ${y.near}`).join('\n')}` : '没有标黄。',
          done.doubtful.length && `原文对不上，标了黄：\n${say(done.doubtful)}\n抄错了原文的，重新调 next_step，改好 values 再填一次；扫描件认不清的留给律师。`,
          done.flagged.length && `这几处的值没有依据，标了黄：${some(done.flagged)}。有依据的，重新调 next_step，补上 values 再填一次。`,
          done.foreign.length && `模板里留着的，不是本案的或没有依据（如别的律所、旧案），标了黄：${some(done.foreign)}。有依据的，重新调 next_step 改成本案的。`,
          done.pictures.length && `模板的${done.pictures.join('、')}里有图片或水印，工具看不出是不是本所的，请律师打开看一眼（告诉律师这句）。`,
          done.lost.length && `旧那份里的这几处没有带进来：\n${done.lost.map((x) => `- ${x}`).join('\n')}\n新模板里用得上的，重新调 next_step 补上（不是黄色处的，asked 写「自查：漏了旧那份里的」）；用不上的，照样列给律师听。旧的那份在「文书/旧版」里。`,
          done.confirm && `请律师确认（这句没有标黄，要原话带给律师）：${done.confirm}`,
          done.loose && `其中 ${done.loose} 段是自己拟的或依据对不上，工具整段标了黄。确有依据的才补 basis 再写一次，其余留给律师定。`,
          done.missing.length && `没找到或不适用的：${done.missing.map((x) => x.name).join('、')}`,
          done.passed.length && `和法院文书不一致，没有采用（告诉律师一句）：\n${say(done.passed)}`,
          done.spoken.length && `照律师的话写的：\n${say(done.spoken)}`,
          ask.length && `等律师定的，面板上也列着，点一个就改好：\n${ask.map((a) => `- ${a.name}：${a.options.map((o) => `「${o.value}」（${o.source}）`).join('、')}${a.several ? '；也可能都对，不止一个' : ''}`).join('\n')}`,
          `如果你是子 agent，只交回三样：一两句结果（带上等律师定的事${done.lost.length ? '、没有带进来的那几处' : ''}${done.confirm ? '，并原样抄上「请律师确认」那句' : ''}）、标黄项、文件位置。`,
        ].filter(Boolean).join('\n'),
      };
    },
  },
  open_document: {
    title: '打开文书',
    description: '用电脑默认的程序（如 Word）打开一份已出的文书，或它用的空白模板。',
    properties: { case: caseName, flow: flowName, title: text('文书名称'), module: text('阶段名称，几个阶段里有同名文书时才给'), id: text('只由面板给'), builtin: flag('和 template 一起给：不管现在用哪份，打开自带的那份看'), template: flag('打开这一份用的空白模板。自带的打开的是只读副本，其余是原件，改完存盘就生效') },
    required: ['title'],
    readOnly: true,
    async run(args) {
      const c = ofFlow(args) ? findFlow(args.flow) : findCase(args.case);
      const { node } = locate(c, args.title, args.module, args.id);
      if (args.template || c.flow) {
        const { path, file } = toOpen(c, node, args.builtin);
        await openFile(path, file ? where(c, file) : path);
        const said = `已打开《${node.title}》${args.builtin ? '自带的' : '用的'}模板`;
        return { text: said, data: { said } };
      }
      if (node.elsewhere) throw new Error(`《${node.title}》是在别处办好的，工作台里没有文件`);
      if (node.state === 'todo') throw new Error(node.file ? `《${node.title}》的文件不见了：${node.file}` : `《${node.title}》还没有出`);
      await openFile(join(c.folder, ...node.file.split('/')), where(c, node.file));
      return one(c, `已打开《${node.title}》。`);
    },
  },
};

const methods = {
  initialize: ({ protocolVersion } = {}) => ({
    protocolVersion: VERSIONS.includes(protocolVersion) ? protocolVersion : VERSIONS[0],
    capabilities: { tools: {}, resources: {} },
    serverInfo: { name: 'lawyerbench', title: '律师工作台', version: VERSION },
    instructions: '办案顺序：新建案件、导入材料、载入流程图、下一步。案件办到一半的，载入图后先认出已办好的，请律师确认，再写下一份。律师要的是少操作，能自己判断的不要问。只说「接着办」的例外：先汇报进度，问要不要写下一份。' +
      '律师说「下一步」、点名要出哪一份、或要改某份文书时，派一个子 agent 去写，不带对话历史，只告诉它案件、文书名和律师这次的原话；派不了就自己写。一次只出一份。',
  }),
  ping: () => ({}),
  'tools/list': () => ({
    tools: Object.entries(tools).map(([name, t]) => ({
      name,
      title: t.title,
      description: t.description,
      inputSchema: { type: 'object', properties: t.properties, required: t.required },
      annotations: { readOnlyHint: !!t.readOnly, destructiveHint: !!t.destructive, openWorldHint: false },
      _meta: t._meta,
      icons: t.icons,
    })),
  }),
  'tools/call': async ({ name, arguments: args }) => {
    if (!Object.hasOwn(tools, name)) throw Object.assign(new Error(`没有这个工具：${name}`), { code: -32602 });
    let result;
    try {
      const { text, data, content } = await first(() => tools[name].run(args ?? {}));
      // Codex 有 structuredContent 时只把它给模型看，所以话也放一份进去。
      result = { content: content ?? [{ type: 'text', text }], ...(data && { structuredContent: { message: text, ...data } }) };
    } catch (e) {
      result = { content: [{ type: 'text', text: e.message }], isError: true };
    }
    if (scanMode() === '只用本地') {
      result.content.push({ type: 'text', text: LOCAL_ONLY });
      if (result.structuredContent) result.structuredContent.message += `\n${LOCAL_ONLY}`;
    }
    return result;
  },
  'resources/list': () => ({ resources: [{ uri: CARD, name: '进度卡片', mimeType: MIME }] }),
  'resources/templates/list': () => ({ resourceTemplates: [] }),
  'resources/read': ({ uri }) => {
    if (uri !== CARD) throw Object.assign(new Error(`没有这个资源：${uri}`), { code: -32002 });
    // Codex 和 Claude 都把 fullscreen 放在对话右侧的侧栏里；放不下时留在对话中。
    // 两家读的位置不同：Claude 读 ui，Codex 读 openai/ui。
    const modes = { availableDisplayModes: ['inline', 'fullscreen'], preferredDisplayMode: 'fullscreen' };
    const _meta = { ui: { prefersBorder: false, ...modes }, 'openai/ui': modes };
    return { contents: [{ uri, mimeType: MIME, text: local('./card.html').replace('{{VERSION}}', VERSION).replace('{{ICON}}', () => ICON.replace(/<\/?svg[^>]*>/g, '')), _meta }] };
  },
};

bringOld();
createInterface({ input: process.stdin }).on('line', async (raw) => {
  if (!raw.trim()) return;
  const reply = (body) => process.stdout.write(JSON.stringify({ jsonrpc: '2.0', ...body }) + '\n');
  let msg;
  try {
    msg = JSON.parse(raw);
  } catch {
    return reply({ id: null, error: { code: -32700, message: 'Parse error' } });
  }
  if (msg.id === undefined || !msg.method) return; // 通知，或对方的应答
  try {
    if (!Object.hasOwn(methods, msg.method)) throw Object.assign(new Error(`Method not found: ${msg.method}`), { code: -32601 });
    reply({ id: msg.id, result: await methods[msg.method](msg.params ?? {}) });
  } catch (e) {
    reply({ id: msg.id, error: { code: e.code ?? -32603, message: e.message } });
  }
}).on('close', stop); // 客户端退出后不再试读
