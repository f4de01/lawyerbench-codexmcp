// 改案件的流程图：加、删、改名、改标记。节点认的是 id，名称只是标签，所以改名以后模板、依据都还在；写好的 Word 跟着改文件名。
import { claim, elsewhere, guard, undo } from './claims.mjs';
import { newId } from './builtin.mjs';
import { readSource } from './flows.mjs';
import { adopt, renameNode } from './templates.mjs';
import { misnamed, checkModules, everyCase, fileName, findCase, follow, nfc, stateNow, tplOf, updateCase } from './store.mjs';

const ACTIONS = ['add', 'remove', 'set', 'restore', 'undo', 'reset'];

// 改一处，回要说的话，面板和对话里说的是同一句。没给 title 就是改阶段。
// Word 正开着的，图先改，文件名等关掉以后再跟上，见 catchUp。
export function edit(c, args) {
  if (!ACTIONS.includes(args.action)) throw new Error(`action 只能是 ${ACTIONS.join('、')}`);
  if (args.move && (args.to || args.first || args.after)) throw new Error('move 不能和 to、first、after 一起给');
  if (c.flow && (['restore', 'reset'].includes(args.action) || ['skip', 'state', 'file', 'reuse', 'old'].some((key) => args[key] !== undefined))) throw new Error('「本案不需要」、进度、已移除、恢复成来源的样子，只在案件里有，流程里没有');
  const late = misnamed(c).map((x) => x.n.id);
  const before = shot(c);
  const change = { undo: takeBack, reset, restore }[args.action] ?? (args.title === undefined && !args.id ? editStage : editNode);
  const { said, ids, touched = [] } = change(c, args);
  c.modules = checkModules(c.modules, c.folder);
  if (args.action !== 'undo' && !onlyProgress(args)) remember(c, before, said.join('；'), ids);
  adopt(c);
  const busy = follow(c).filter((n) => touched.includes(n.id) || !late.includes(n.id));
  if (busy.length) said.push(`${busy.map((n) => `《${n.title}》`).join('')}的文件正开着或被占用，图已改好，文件名等关掉以后再跟上`);
  return said.join('；');
}

// 只说办好了、改回未出的，不算改图的一步。
const onlyProgress = (args) => args.action === 'set' && Object.keys(args).every((key) => ['case', 'action', 'module', 'title', 'id', 'state', 'file'].includes(key));

// 一列节点，或一列阶段：说话时节点写《》，阶段写「」。
const nodesOf = (m) => ({ list: m.nodes, where: `「${m.title}」里`, q: (t) => `《${t}》` });
const stagesOf = (c) => ({ list: c.modules, where: '图上', q: (t) => `「${t}」` });
const find = (list, key) => list.findIndex((x) => x.id === key || x.title === nfc(key)); // 面板给 id，打字的给名称
function stageOf(c, title) {
  const m = c.modules[find(c.modules, title)];
  if (!m) throw new Error(`没有「${nfc(title)}」这个阶段。现有：${c.modules.map((x) => x.title).join('、')}`);
  return m;
}
// 同一阶段里的节点、各个阶段，都不重名；要拿来做文件名和文件夹名。
function fresh({ list, where, q }, title, self) {
  const name = nfc(title);
  fileName(name); // 空的、全是符号的，在这里就拒绝
  if (name.length > 80) throw new Error('名称太长，最多 80 个字');
  if (list.some((x) => x !== self && x.title === name)) throw new Error(`${where}已有${q(name)}，不能重名`);
  return name;
}
// 放进一列：first 是最前面，after 是某一个后面，都没给就是末尾。
function put({ list, where, q }, x, { first, after }) {
  const before = first ? -1 : after ? find(list, after) : list.length - 1;
  if (after && !first && before < 0) throw new Error(`${where}没有${q(nfc(after))}`);
  list.splice(before + 1, 0, x);
}
// 在一列里挪动，没要挪的不动。
function shift(row, x, { move, first, after }) {
  const { list, q } = row;
  const i = list.indexOf(x);
  if (move) {
    if (!['up', 'down'].includes(move)) throw new Error('move 只能是 up 或 down');
    const to = move === 'up' ? i - 1 : i + 1;
    if (!list[to]) throw new Error(`${q(x.title)}已经在最${move === 'up' ? '前' : '后'}面了`);
    [list[i], list[to]] = [list[to], x];
  } else {
    if (!first && find(list, after) === i) throw new Error('after 不能是它自己');
    list.splice(i, 1);
    put(row, x, { first, after });
  }
}
const moves = (args) => !!(args.move || args.first || args.after);

function editStage(c, args) {
  const row = stagesOf(c);
  if (args.action === 'add') {
    const title = fresh(row, args.module);
    put(row, { title, nodes: [] }, args);
    return { said: [`已加上阶段「${title}」`] };
  }
  const m = stageOf(c, args.module);
  if (args.action === 'remove') return removeStage(c, m, args);
  if (!moves(args) && args.name === undefined) throw new Error('没写 title 是改阶段，要给 name、move、first 或 after；改节点要写 title');
  const was = m.title;
  const said = [];
  if (moves(args)) {
    shift(row, m, args);
    said.push(`已挪动阶段「${was}」`);
  }
  if (args.name !== undefined) {
    m.title = fresh(row, args.name, m);
    for (const x of c.removed ?? []) if (x.module === was) x.module = m.title; // 恢复时还认得回来
    said.push(`阶段「${was}」已改名为「${m.title}」`);
  }
  return { said, touched: m.nodes.map((n) => n.id) };
}

function editNode(c, args) {
  // 面板给 id：画面可能是旧的，名称也许已经给了别的节点
  const by = args.id && c.modules.flatMap((m) => m.nodes.map((n) => ({ m, n }))).find((x) => x.n.id === args.id);
  if (args.id && !by) throw new Error('这一份刚刚在别处被删掉了，没有改');
  const m = by?.m ?? stageOf(c, args.module);
  const row = nodesOf(m);
  if (args.action === 'add') {
    const title = fresh(row, args.title);
    const old = gone(c).findLast((x) => (args.old ? x.node.id === args.old : x.node.title === title));
    if (args.reuse && !old) throw new Error(`「已移除」里没有《${title}》，可能已经在别处恢复了，没有加`);
    if (old && args.reuse === undefined) throw new Error(`「已移除」里有《${title}》（${old.node.file ? `Word 在 ${old.node.file}` : '在别处办好的，没有文件'}）。先问律师要不要接上原来那份：接上给 reuse: true，另起一份新的给 reuse: false`);
    if (old && args.reuse) {
      old.node.title = title;
      const said = putBack(c, old, m, args);
      return { said: [`已接上原来的《${title}》`, ...said, ...mark(c, m, old.node, args)], touched: [old.node.id] };
    }
    const node = { title, state: 'todo' };
    put(row, node, args);
    return { said: [`已加上《${node.title}》`, ...mark(c, m, node, args)] };
  }
  const node = by?.n ?? m.nodes[find(m.nodes, args.title)];
  if (!node) throw new Error(`${row.where}没有《${nfc(args.title)}》`);
  const was = node.title;
  if (args.action === 'remove') {
    if (!args.confirm) throw new Error(`${doom(node, c)}${shut(c)}。先问律师，同意了带 confirm: true 再调一次`);
    drop(c, m, node);
    return { said: [`已删去《${was}》${hasWork(node) ? '，放进「已移除」' : ''}`] };
  }
  const said = [];
  const to = args.to === undefined ? m : stageOf(c, args.to);
  if (to !== m) {
    fresh(nodesOf(to), args.name ?? was);
    m.nodes.splice(m.nodes.indexOf(node), 1);
    put(nodesOf(to), node, args);
    said.push(`《${was}》已挪到「${to.title}」`);
    if (node.choice && m.nodes.some((n) => n.choice === node.choice)) {
      said.push(`原来和它几份里选一份的，留在「${m.title}」，不再算一组`);
    }
  } else if (moves(args)) {
    shift(row, node, args);
    said.push(`已挪动《${was}》`);
  }
  said.push(...mark(c, to, node, args));
  if (node.state !== 'todo' && args.state === undefined) guard(to, node);
  if (args.name !== undefined && nfc(args.name) !== was) {
    renameNode(c, node, fresh(nodesOf(to), args.name, node));
    said.push(`《${was}》已改名为《${node.title}》`);
  }
  return { said: said.length ? said : [`已改好《${was}》`], touched: [node.id] };
}
// ---- 删除和恢复 ----

// 出过文书的、在别处办好的，删了进「已移除」，依据和进度都留着，能恢复；其余的删了就没了。
const hasWork = (n) => !!(n.file || n.elsewhere);
const doom = (n, c) => (c.flow ? `《${n.title}》从流程里去掉，在办的案件不变` : !hasWork(n) ? `《${n.title}》没出过文书，直接删掉` : n.file && n.state === 'todo' ? `《${n.title}》出过文书，但 ${n.file} 已经找不到了；节点放进「已移除」，能恢复` : n.file ? `《${n.title}》出过文书，${n.file} 留在原处不动，节点放进「已移除」，能恢复` : `《${n.title}》在别处办好了，放进「已移除」，能恢复`);
const shut = (c) => { const n = c.flow ? everyCase().broken.length : 0; return n ? `。有 ${n} 个案件打不开，在用的话没法替它们留模板` : ''; };
function drop(c, m, node, at = m.nodes.indexOf(node)) {
  m.nodes.splice(m.nodes.indexOf(node), 1);
  if (hasWork(node)) c.removed = [...(c.removed ?? []), entryOf({ module: m.title, at, node })];
}
const entryOf = ({ module, at, node: { state, yellow, ...node } }) => ({ module, at, node });
function removeStage(c, m, args) {
  if (m.nodes.length && !args.confirm) throw new Error(`删阶段「${m.title}」，会一起去掉：\n${m.nodes.map((n) => `- ${doom(n, c)}`).join('\n')}${shut(c).replace('。', '\n')}\n先问律师，同意了带 confirm: true 再调一次`);
  const kept = m.nodes.filter(hasWork).length;
  [...m.nodes].forEach((n, i) => drop(c, m, n, i));
  c.modules.splice(c.modules.indexOf(m), 1);
  return { said: [`已删去阶段「${m.title}」${kept ? `，有 ${kept} 份放进「已移除」` : ''}`] };
}
// 「已移除」里的，状态照 Word 现算。
export const gone = (c) => (c.removed ?? []).map((x) => ({ ...x, node: stateNow(c, x.node) }));
function putBack(c, entry, m, place) {
  const { node } = entry;
  c.removed = c.removed.filter((x) => x.node.id !== node.id);
  if (!c.removed.length) delete c.removed;
  put(nodesOf(m), node, place);
  return leaveGroup(m, node);
}
// 几份里选一份的，那一组里已经有别的一份出过了，这一份就不再算在里面。回要说的话。
function leaveGroup(m, node) {
  const group = node.choice;
  if (!group || node.state === 'todo' || !m.nodes.some((n) => n !== node && n.choice === group && n.state !== 'todo')) return [];
  delete node.choice;
  return [`「${group}」这一组已经出过一份，《${node.title}》不再算在里面`];
}
function restore(c, args) {
  const all = gone(c);
  const entry = args.id ? all.find((x) => x.node.id === args.id) : all.findLast((x) => x.node.title === nfc(args.title));
  if (!entry) throw new Error(all.length ? `「已移除」里没有这一份。有：${all.map((x) => `《${x.node.title}》`).join('')}` : '「已移除」里什么都没有');
  const { node } = entry;
  const home = c.modules.find((m) => m.title === entry.module);
  if (!c.modules.length) c.modules.push({ title: entry.module, nodes: [] });
  const m = home ?? c.modules.at(-1);
  const was = node.title;
  for (let i = 2; m.nodes.some((n) => n.title === node.title); i++) renameNode(c, node, `${was}（${i}）`);
  const before = home && m.nodes[Math.min(entry.at, m.nodes.length) - 1];
  const more = putBack(c, entry, m, !home ? {} : before ? { after: before.id } : { first: true });
  const said = [`《${was}》已恢复到「${m.title}」`];
  if (node.title !== was) said.push(`那里已有同名的，这一份改叫《${node.title}》`);
  return { said: [...said, ...more], touched: [node.id] };
}

// ---- 撤销 ----

// 一步记一张改动前的图，最多 20 张。只管图：模板、写过的 Word、依据和进度照现在的。
const SHAPE = ['title', 'conditional', 'choice', 'skip', 'deadline'];
const LAST = 20;
function shot(c) {
  // 除了图，只多记几样删了没写过的节点以后还要还给它的
  const kept = (n) => ({ id: n.id, doc: n.doc, ...Object.fromEntries(SHAPE.filter((key) => n[key]).map((key) => [key, n[key]])), ...tplOf(n), kinds: n.kinds, also: n.also, maybe: n.maybe, refused: n.refused });
  return structuredClone({ source: c.source, modules: c.modules.map((m) => ({ title: m.title, nodes: m.nodes.map(kept) })), removed: (c.removed ?? []).map(({ module, at, node }) => ({ module, at, id: node.id })) });
}
// ids 是这一步里换过的 id，见 relabel。案件第一次有图，不算一步。
function remember(c, before, label, ids = {}) {
  if ((!c.flow && !before.modules.length && !before.removed.length && !c.undo) || JSON.stringify(shot(c)) === JSON.stringify(before)) return;
  const { source, ...rest } = before;
  const moved = JSON.stringify(source) !== JSON.stringify(c.source); // 换了来源的才记，免得撤别的一步时把后来另存的来源也退掉
  c.undo = [...(c.undo ?? []), { label, ...rest, ...(moved && { from: source ?? null }), ...(Object.keys(ids).length && { ids }) }].slice(-LAST);
}
// 把图换成 modules 的样子。还认得出的节点带着现在的进度和模板；图上没有了、又写过的进「已移除」。
// removed 是那时候「已移除」里有哪些。回要说的话。
function reshape(c, modules, removed = []) {
  const current = [...gone(c), ...c.modules.flatMap((m) => m.nodes.map((node, at) => ({ module: m.title, at, node })))];
  const now = new Map(current.map((x) => [x.node.id, x.node]));
  const used = new Set(modules.flatMap((m) => m.nodes.map((n) => n.id)));
  const next = modules.map((m) => ({ title: m.title, nodes: m.nodes.map((n) => {
    const node = now.get(n.id) ?? { ...n, state: 'todo' };
    if (node.title !== n.title) renameNode(c, node, n.title);
    for (const key of SHAPE) node[key] = n[key];
    if (node.state !== 'todo') delete node.skip;
    return node;
  }) }));
  c.modules = next;
  const then = new Map(removed.map(({ id, ...x }) => [id, x]));
  c.removed = current.filter((x) => !used.has(x.node.id) && hasWork(x.node)).map((x) => entryOf({ ...x, ...then.get(x.node.id) }));
  if (!c.removed.length) delete c.removed;
  return c.modules.flatMap((m) => m.nodes.flatMap((n) => leaveGroup(m, n)));
}
// 换一张图时，同一份文书在两张图里的 id 可能不同：map 是 { 现在的 id: 换成的 id }。没对上、却占着那个 id 的，让开，也记进 map。
function relabel(c, map) {
  const taken = new Set(Object.values(map));
  for (const n of [...c.modules.flatMap((m) => m.nodes), ...(c.removed ?? []).map((x) => x.node)]) {
    if (!map[n.id] && taken.has(n.id)) map[n.id] = newId();
    n.id = map[n.id] ?? n.id;
  }
}
// 换成另一张图，或模型重写的图（rewritten）。同一份文书的进度、依据、模板跟过来：先认 id，再认同一阶段同名的，再认同名的，图上的先于「已移除」的。
// 对不上又写过的，没同意（agreed）就不换。回要说的话。
function exchange(c, modules, { rewritten, agreed, skips }) {
  const pool = [...c.modules.flatMap((m) => m.nodes.map((node) => ({ module: m.title, node, here: true }))), ...(c.removed ?? [])];
  const pairs = new Map();
  for (const is of [(x, m, n) => x.node.id === n.id, (x, m, n) => x.module === m.title && x.node.title === n.title, (x, m, n) => x.node.title === n.title]) {
    for (const m of modules) for (const n of m.nodes) {
      const i = pairs.has(n) ? -1 : pool.findIndex((x) => is(x, m, n));
      if (i >= 0) pairs.set(n, pool.splice(i, 1)[0]);
    }
  }
  const lost = pool.filter((x) => x.here && hasWork(x.node)).map((x) => `《${x.node.title}》`);
  if (lost.length && !agreed) throw new Error(`新图里没有这些已有进度的节点：${lost.slice(0, 20).join('')}${lost.length > 20 ? ` 等 ${lost.length} 份` : ''}。先问用户要不要换；换了放进「已移除」，能恢复，Word 不动`);
  const ids = {};
  for (const [n, { node }] of pairs) {
    if (rewritten) Object.assign(n, { id: node.id, doc: node.doc });
    else if (n.id !== node.id) ids[node.id] = n.id;
    if (!rewritten) node.doc = n.doc;
    if (skips) n.skip = node.skip;
  }
  relabel(c, ids);
  return { said: reshape(c, modules), ids, kept: pairs.size > 0 };
}
export function loadGraph(c, modules, { source, agreed }) {
  const before = shot(c);
  const { said, ids, kept } = exchange(c, modules, { rewritten: !source, agreed, skips: true });
  c.modules = checkModules(c.modules, c.folder);
  if (source || !kept) c.source = source;
  remember(c, before, source ? `已载入「${source.name}」` : '已重写流程图', ids);
  adopt(c);
  return said;
}
const everyId = (c) => c.modules.flatMap((m) => m.nodes.map((n) => n.id));
const nodesIn = ({ modules }) => modules.flatMap((m) => m.nodes);
function takeBack(c) {
  const last = c.undo?.pop();
  if (!last) throw new Error('没有可以撤销的了');
  relabel(c, Object.fromEntries(Object.entries(last.ids ?? {}).map(([was, now]) => [now, was])));
  const more = reshape(c, last.modules, last.removed);
  // 退回到的那张流程已经删了、或少了这一份：当时替案件留的模板在那一步里，给现在的节点用上
  const live = new Map(nodesIn(c).map((n) => [n.id, n]));
  for (const { id, tpl, tplBase, tplKept } of nodesIn(last)) if (tplKept && !live.get(id).tpl) Object.assign(live.get(id), { tpl, tplBase, tplKept });
  if (last.from !== undefined) c.source = last.from ?? undefined;
  return { said: [`已撤销这一步：“${last.label}”`, ...more, c.undo.length ? `还能撤 ${c.undo.length} 步` : '没有更早的了'], touched: everyId(c) };
}
function reset(c) {
  if (!c.source) throw new Error('这个案件没有记来源，恢复不了');
  const { modules, source } = readSource(c.source);
  const before = JSON.stringify(shot(c));
  const { said, ids } = exchange(c, modules, { agreed: true });
  if (JSON.stringify(shot(c)) === before) return { said: [`和「${source.name}」现在的样子一样，没有要恢复的`] };
  return { said: [`已恢复成「${source.name}」的样子`, ...said], ids, touched: everyId(c) };
}

// 标记、期限、进度。空串和 false 是去掉；本来就是那样的不提。
function mark(c, m, node, args) {
  const said = [];
  for (const [key, label] of [['conditional', '有这种情形才出'], ['skip', '本案不需要']]) {
    if (args[key] === undefined || args[key] === !!node[key]) continue;
    if (typeof args[key] !== 'boolean') throw new Error(`${key} 只能是 true 或 false`);
    if (key === 'skip' && args.skip && node.state !== 'todo') throw new Error(`《${node.title}》已经有了。本案不需要的，先改回未出`);
    node[key] = args[key];
    said.push(node[key] ? `《${node.title}》已标上「${label}」` : `《${node.title}》去掉了「${label}」`);
  }
  if (args.choice !== undefined && nfc(args.choice) !== nfc(node.choice)) {
    const was = node.choice;
    node.choice = nfc(args.choice);
    said.push(node.choice ? `《${node.title}》算进「${node.choice}」，这一组只出一份` : `《${node.title}》已移出「${was}」这一组`);
  }
  if (args.deadline !== undefined && nfc(args.deadline) !== nfc(node.deadline)) {
    node.deadline = nfc(args.deadline);
    said.push(node.deadline ? `《${node.title}》的期限已记下` : `《${node.title}》的期限已清空`);
  }
  if (args.state === 'todo') {
    undo(node);
    said.push(`《${node.title}》已改回未出`);
  } else if (args.state === 'done') {
    args.file ? claim(c, m, node, args.file) : elsewhere(m, node);
    said.push(`《${node.title}》已记为办好`);
  }
  return said;
}

// 打开案件时调：上次没跟上的文件名再试一次，成了说一声。
export function catchUp(name) {
  const c = findCase(name);
  if (!misnamed(c).some((x) => x.free)) return { c, said: '' };
  let done = [];
  try {
    done = updateCase(c.name, (now) => {
      const was = new Map(now.modules.flatMap((m) => m.nodes.map((n) => [n, n.file])));
      follow(now);
      const moved = [...was].filter(([n, file]) => n.file !== file).map(([n]) => n);
      if (!moved.length) throw new Error('一份也没跟上，不用存');
      return moved;
    }, 5);
  } catch { /* 还被占着，别的对话正在写，或文件夹是只读的，下次再试 */ }
  return { c: findCase(c.name), said: done.length ? `${done.map((n) => `《${n.title}》`).join('')}的文件名已经跟上` : '' };
}
