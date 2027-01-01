// 把案件的图连同模板存成「我的流程」：另存一张，或存回来源那张。还有换模板、直接改流程：都要顾到用它的案件。
import { existsSync, readFileSync, readdirSync, rmSync } from 'node:fs';
import { basename, join } from 'node:path';
import { newId } from './builtin.mjs';
import { backUp, flowOf, flows, freeName, lockFlows, newFlow, ownFlow, tellCases, writeFlow, writeTemplates } from './flows.mjs';
import { atSource, back, cleaned, copy, doubt, dropOwn, giveBack, inFlow, keepOwn, kit, noteWritten, page, pick, putTemplate, shared, swap, templateFor, templateOf, unnoted, use } from './templates.mjs';
import { trash } from './trash.mjs';
import { checkModules, everyCase, everyNode, fileName, findCase, nfc, pastNodes, today, updateCase, updateIn } from './store.mjs';

const nodesOf = (c) => c.modules.flatMap((m) => m.nodes);

// 要存到哪张、会带上哪几份本案的模板，还没动手。name 不给就是存回来源那张。doubt 是默认不带的原因。
export function plan(c, { name, replace }) {
  if (!c.modules.length) throw new Error('这个案件还没有流程图');
  const back = name === undefined;
  const flow = back ? c.source?.kind === '我的' && flowOf(c) : flows().find((f) => f.name === nfc(name));
  if (back && !flow) throw new Error(c.source?.kind === '我的' ? `来源「${c.source.name}」找不到了，或读不出来，只能另存：给个名称` : '来源不是「我的流程」，只能另存：给个名称');
  if (!back && flow && !replace) throw new Error(`已有叫「${flow.name}」的流程。换个名称；律师明说要覆盖，再带 replace`);
  const want = flow?.name ?? freeName(name);
  const things = kit(c);
  const carry = c.modules.flatMap((m) => m.nodes.flatMap((n) => {
    const t = templateOf(c, n, things);
    if (t?.kind !== '本案') return [];
    const why = doubt(n, t.path);
    const twice = nodesOf(c).some((x) => x !== n && x.title === n.title);
    return [{ id: n.id, title: twice ? `${m.title}/${n.title}` : n.title, file: basename(t.name), ...(why && { doubt: why }) }];
  }));
  return { back, flow, name: want, carry };
}

// 节点接上原来的 was：别的案件里还是原来的 id，记着；要哪几种材料，新的没写就照旧。
function inherit(n, was) {
  const also = was && [...new Set([...(n.also ?? []), ...(was.also ?? []), was.id])].filter((id) => id !== n.id);
  if (also?.length) n.also = also;
  n.kinds ??= was?.kinds;
}
// carry 是要带上的那几份的名称（plan 里那样写的）或 id，不给就是除了有疑问的都带。回要说的话。
export const save = (caseName, args) => lockFlows(() => {
  const c = findCase(caseName);
  const { back, flow, name, carry } = plan(c, args);
  const wanted = args.carry?.map(nfc);
  const taken = carry.filter((x) => (wanted ? wanted.includes(x.id) || wanted.includes(x.title) : !x.doubt));
  const odd = wanted?.filter((w) => !carry.some((x) => [x.id, x.title].includes(w)));
  if (odd?.length) throw new Error(`这几份没有本案的模板，或几个阶段里都有，要写成 阶段/名称：${odd.map((x) => `《${x}》`).join('')}`);
  const broken = taken.filter((x) => x.doubt === '打不开');
  if (broken.length) throw new Error(`${broken.map((x) => `《${x.title}》的「${x.file}」`).join('、')}打不开，不能带进流程`);
  const ids = new Set(taken.map((x) => x.id));

  // 每个节点带哪个文件：先都读进来，读不出来就一样不动
  const things = kit(c);
  const files = new Map();
  const names = new Map(); // 现在用的叫什么
  const lost = [];
  for (const n of nodesOf(c)) {
    const now = templateOf(c, n, things);
    names.set(n.id, now?.name);
    const from = now?.kind === '本案' && !ids.has(n.id) ? dropOwn(c, structuredClone(n)) : n;
    const t = templateOf(c, from, things);
    if (t && t.kind !== '自带') files.set(n.id, { file: basename(t.name), buf: readFileSync(t.path), base: (t.kind === '本案' ? n : inFlow(c, n, things.flow))?.tplBase });
    else if (templateFor(c, from, things).lost) lost.push(`《${n.title}》`);
  }
  const target = flow ?? newFlow(name);
  // 流程自己的撤销记录不留：那几步说的是原来那张图
  const next = { ...target, undo: undefined, modules: checkModules(c.modules) };
  if (flow) backUp(flow);
  for (const n of nodesOf(next)) {
    const [was, mine] = [inFlow(next, n, target), files.get(n.id)];
    inherit(n, was);
    if (mine) Object.assign(n, { tpl: putTemplate(target, nodesOf(target), mine.file, mine.buf), tplBase: mine.base });
    const changed = was?.tpl && was.tpl !== n.tpl;
    if (changed || was?.tplOld) n.tplOld = changed ? { tpl: was.tpl } : was.tplOld;
  }
  updateIn(c.folder, (now) => keepUnder(now, next, true));
  const left = flow ? keepInCases(flow, next, c.folder) : [];
  writeFlow(next);
  updateIn(c.folder, (now) => {
    for (const n of nodesOf(now)) if (ids.has(n.id)) dropOwn(now, n); // 带进流程的，以后跟着流程走
    now.source = { kind: '我的', id: target.id, name };
    const then = kit(now);
    for (const n of nodesOf(now)) if (n.wrote && n.wrote.name === names.get(n.id)) n.wrote.name = templateOf(now, n, then)?.name ?? ''; // 还是那一份，换了地方
  });
  // 没有节点再用的清掉，「上一版」里还有
  const used = (f) => new Set(nodesOf(f).flatMap((n) => [n.tpl, n.tplOld?.tpl]));
  const [had, has] = [used(target), used(next)];
  for (const f of readdirSync(join(target.folder, '模板'))) if (had.has(`模板/${f}`) && !has.has(`模板/${f}`)) rmSync(join(target.folder, '模板', f), { force: true });
  const without = carry.filter((x) => !ids.has(x.id)).map((x) => `《${x.title}》`);
  return [
    `${back ? '已存回' : flow ? '已覆盖' : '已存为'}我的流程「${name}」，${nodesOf(next).length} 个节点，带上 ${files.size} 份模板`,
    without.length && `${without.join('')}的模板没有带，仍只用在本案`,
    lost.length && `${lost.join('')}原来的模板找不到了，没有带`,
    flow && '原来那版留了底',
    ...left,
  ].filter(Boolean).join('；');
});

// 流程 next.id 要换成 next 的样子：案件里用着、以后要没有了的那几份，照现在用的各留一份在案件里。回留了几份。
// 「已移除」的、撤销能找回来的也算；撤销会把来源也退回去的，照那时候的来源看。moving 是案件自己要改用 next。
function keepUnder(c, next, moving) {
  const here = new Set(nodesOf(c).map((n) => n.id));
  let leaving = moving || c.source?.id === next.id;
  const leavesNow = leaving;
  const views = [{ view: c, leaving, nodes: nodesOf(c) }, { view: c, leaving, nodes: (c.removed ?? []).map((x) => x.node) }];
  let { source } = c;
  for (const { from, modules } of [...(c.undo ?? [])].reverse()) {
    if (from !== undefined) [source, leaving] = [from ?? undefined, from?.id === next.id];
    const view = { ...c, source, modules };
    views.push({ view, leaving, nodes: nodesOf(view).filter((n) => !here.has(n.id) || (leaving && !leavesNow)) });
  }
  return views.filter((x) => x.leaving).reduce((count, x) => {
    const [now, then] = [kit(x.view), kit(x.view, next)];
    for (const n of x.nodes) n.kinds ??= now.flow && inFlow(x.view, n, now.flow)?.kinds; // 要哪几种材料，也只有流程里记着
    return count + x.nodes.filter((n) => {
      const t = templateOf(x.view, n, now);
      if (!shared(t) || shared(templateOf(x.view, n, then))) return false;
      const base = inFlow(x.view, n, now.flow)?.tplBase;
      keepOwn(c, n, t, next.id);
      if (base) n.tplBase = base;
      return true;
    }).length;
  }, 0);
}
// 案件里记着模板的全部节点：图上的、「已移除」的、撤销能找回来的。
const allNodes = (c) => [...everyNode(c), ...pastNodes(c)];
// 用这张流程的案件：撤销能退回到它的也算。
const usesFlow = (c, id) => [c.source, ...(c.undo ?? []).map((x) => x.from)].some((s) => s?.id === id);
// 替案件留过的，流程里又有了就收回。
function giveBackIn(flow) {
  for (const c of everyCase().cases.filter((x) => usesFlow(x, flow.id) && allNodes(x).some((n) => n.tplKept?.flow === flow.id))) {
    try {
      updateIn(c.folder, (now) => { const all = allNodes(now); for (const n of all) giveBack(now, n, flow, all); });
    } catch { /* 案件正被占用：仍用着替它留的那份，照常能出 */ }
  }
}
// 流程要换成 next：用它的其他案件照常能出，移走的也算。回要说的话。
function keepInCases(flow, next, except) {
  const { cases, broken } = everyCase();
  const kept = cases.filter((c) => c.folder !== except && usesFlow(c, flow.id) && updateIn(c.folder, (now) => keepUnder(now, next)));
  const at = (f) => new Set(f.modules.flatMap((m) => m.nodes.filter((n) => n.tpl).map((n) => [n.id, m.title, n.title].join('/'))));
  const still = at(next);
  const dropped = [...at(flow)].some((x) => !still.has(x));
  return [
    kept.length && `新的一版里没有的那几份，${kept.map((c) => `「${c.name}」`).join('')}还在用，模板已各留一份`,
    dropped && broken.length && `有 ${broken.length} 个案件打不开，没能留：${broken.map((x) => x.folder).join('、')}`,
  ].filter(Boolean);
}

// 改一张流程的图。用它的案件图不变；去掉了的那几份，案件里各留一份模板。回要说的话。
export const changeFlow = (key, change) => lockFlows(() => {
  const flow = ownFlow(key);
  const was = structuredClone(flow);
  const said = [change(flow), ...keepInCases(was, flow)];
  writeFlow(flow);
  giveBackIn(flow);
  return said.join('；');
});
// 删一张流程会牵连哪些案件，连移走的；打不开的列文件夹。
export function usersOf(key) {
  const { id } = ownFlow(key);
  const { cases, broken } = everyCase();
  return { cases: cases.filter((c) => c.source?.id === id).map((c) => c.name), broken: broken.map((x) => x.folder) };
}
const whyNot = (e) => (['EPERM', 'EACCES', 'EBUSY'].includes(e.code) ? '有文件正开着，关掉 Word 等程序再试' : e.message);
// 删一张流程：先让在用的案件各留一份模板，再放进回收站，最后去掉案件的来源。放不进回收站就照旧。回要说的话。
export const deleteFlow = (key) => lockFlows(() => {
  const flow = ownFlow(key);
  const kept = [];
  const users = everyCase().cases.filter((c) => usesFlow(c, flow.id));
  try {
    for (const c of users) if (updateIn(c.folder, (now) => keepUnder(now, { ...flow, modules: [] })) && c.source?.id === flow.id) kept.push(c);
    trash(flow.folder);
  } catch (e) {
    giveBackIn(flow);
    throw new Error(`没有删，流程照旧：${whyNot(e)}`);
  }
  for (const c of users) {
    try {
      updateIn(c.folder, (now) => {
        if (now.source?.id === flow.id) delete now.source;
        for (const x of now.undo ?? []) if (x.from?.id === flow.id) x.from = null;
      });
    } catch { /* 案件正被占用：来源写着找不到了，不碍事 */ }
  }
  return [`「${flow.name}」已放进回收站`, kept.length && `${kept.map((c) => `「${c.name}」`).join('')}还没出的各留了一份模板，照常能出`].filter(Boolean).join('；');
});
// 律师自己加的那份写过一次了：要哪几种材料，也记进它的流程，用这张流程的案件都有提示。记不成（文件夹只读等）不要紧，案件里已经记着。
export function teach(c, node) {
  const there = () => { const flow = node.kinds && c.source?.kind === '我的' && flowOf(c); return flow && { flow, n: inFlow(c, node, flow) }; };
  const unknown = (x) => x?.n && !x.n.kinds;
  if (!unknown(there())) return;
  try {
    lockFlows(() => {
      const x = there();
      if (!unknown(x)) return;
      x.n.kinds = node.kinds;
      writeFlow(x.flow);
    }, 5);
  } catch { /* 下次写的时候再记 */ }
}
// 在流程里换模板，用它的案件都跟着。list 一份一条：at 取出节点，其余同 changeTemplate。
export const changeFlowTemplates = (key, list) => lockFlows(() => {
  const flow = ownFlow(key);
  const said = list.map(({ at, ...args }) => {
    noteAll(flow, [at(flow)]);
    return swapIn(flow, at(flow), args);
  });
  writeFlow(flow);
  return said.join('；');
});
// 案件里一批一起换：always 的写进来源，其余只用在本案。
export function changeTemplates(caseName, list) {
  const [there, here] = [list.filter((x) => x.always), list.filter((x) => !x.always)];
  if (there.length) changeSource(caseName, there);
  if (!here.length) return;
  try {
    updateCase(caseName, (c) => { for (const { at, file } of here) swapIn(c, at(c), { file }); });
  } catch (e) {
    throw new Error(`${there.length ? '以后都用的已经换好，只用在本案的没换成' : '没有换成'}：${e.message}`);
  }
}
// 改案件来源里的模板，来源一次写好；本案自己换过的也跟着来源走，原来那份还换得回来。
const changeSource = (caseName, list, check = () => {}) => lockFlows(() => {
  const c = findCase(caseName);
  check(c);
  const tools = kit(c);
  const found = list.map(({ at, ...args }) => {
    const node = at(c);
    const { flow, there, why } = atSource(c, node, tools);
    if (why) throw new Error(why);
    const { name, said = '', ...got } = args.file ? chosen(c, node, args) : {}; // 本案「模板」里的名字，在流程里不算
    return { at, node, args, flow, there, got, more: said };
  });
  const said = found.map(({ node, args, flow, there, got, more }) => {
    noteAll(flow, [there]);
    return `《${node.title}》${act(flow, there, args, got)}${more}`;
  });
  const { flow } = found[0];
  (flow.builtin ? writeTemplates : writeFlow)(flow);
  const own = (x, at) => templateOf(x, at(x))?.kind === '本案';
  const mine = found.filter(({ at }) => own(c, at));
  if (mine.length) updateIn(c.folder, (now) => { for (const { at } of mine) if (own(now, at)) swap(now, at(now)); });
  return `${said.join('；')}${mine.length ? '，本案也跟着用它' : ''}`;
});
// 整张换成 next（导入的，模板已经放好，流程.json 还没写；在 lockFlows 里调）：旧的进回收站，案件的图不变，没出的用新模板，新的里没有的各留一份。回要说的话。
export function replaceFlow(flow, next) {
  for (const n of nodesOf(next)) inherit(n, inFlow(next, n, flow));
  let left;
  try {
    noteAll(flow, nodesOf(flow));
    left = keepInCases(flow, next);
    // 换下来的改个编号和名称：以后从回收站找回来，是另外一张，不和新的混
    writeFlow({ ...flow, id: newId(), name: `${flow.name.slice(0, 60)}（${today()} 换下来的）` });
    writeFlow(next);
    trash(flow.folder);
  } catch (e) {
    rmSync(next.folder, { recursive: true, force: true });
    if (existsSync(flow.folder)) writeFlow(flow);
    giveBackIn(flow);
    throw new Error(`没有换，原来那张照旧：${whyNot(e)}`);
  }
  giveBackIn(next);
  tellCases(next);
  return [`「${flow.name}」已整张换掉${flow.name === next.name ? '' : `，现在叫「${next.name}」`}，旧的在回收站里`, ...left].join('；');
}
// 流程里要换 theirs 这几份的模板了：用它的案件里早先写好、没记用的是哪份的，先记上。
export function noteAll(flow, theirs) {
  const from = (c) => (flow.builtin ? c.source?.kind === '自带' && c.source.name === flow.name : c.source?.id === flow.id);
  const mine = (c) => (from(c) ? [...nodesOf(c), ...(c.removed ?? []).map((x) => x.node)].filter((n) => unnoted(n) && theirs.includes(inFlow(c, n, flow))) : []);
  for (const c of everyCase().cases.filter((x) => mine(x).length)) updateIn(c.folder, (now) => mine(now).forEach((n) => noteWritten(now, n)));
}
const act = (c, node, { copy: dup, back: to }, got) => (to ? back(c, node, to) : dup ? copy(c, node) : use(c, node, got));
function swapIn(c, node, args) {
  const got = args.file && chosen(c, node, args);
  return `《${node.title}》${act(c, node, args, got)}${got?.said ?? ''}`;
}
// 律师选的那份。给了 clear 的，是清过旧案内容的副本：名称也另起，原来的文件名里常有旧案的当事人。
function chosen(c, node, { file, clear }) {
  const got = pick(c, node, file);
  if (!clear) return got;
  const { buf, count, noted, left } = cleaned(node, got.path, clear);
  const said = [`。${count ? `清空了 ${count} 样旧案内容` : '旧案内容一样没清'}，原件没有动`, noted && '脚注里也清了，出文书时不会填脚注，请打开看看要不要删', left.length && `还留着：${left.join('、')}`].filter(Boolean).join('；');
  return { path: got.path, file: `${fileName(node.title)}.docx`, buf, said };
}
// 给案件里的一份文书换模板：换上 file、复制自带的（copy）、或换回（to）。where 是「以后都用」的改来源那里，用它的案件都跟着；换回看那条退路在哪。
// at 从案件里取出节点。回要说的话。
export function changeTemplate(caseName, at, args) {
  const { file, use: where, back: to } = args;
  const always = (c) => (to ? !!page(c, at(c))[to === '来源' ? 'base' : 'prev']?.always : where === '以后都用');
  const first = always(findCase(caseName));
  const look = (c) => {
    if (always(c) !== first) throw new Error('模板刚在别处换过，没有动。请再看一遍');
    return at(c);
  };
  if (!first) return updateCase(caseName, (c) => swapIn(c, look(c), args));
  return changeSource(caseName, [{ ...args, at }], look);
}
