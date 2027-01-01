// 导入流程包：先读、先查、和本机的比，给律师看；律师选了再写。包是别人给的，只收清单、图和 .docx，多一样就整个不收。
import { existsSync, mkdirSync, readFileSync, rmSync, statSync } from 'node:fs';
import { basename, join } from 'node:path';
import { openZip } from './archive.mjs';
import { VERSION, builtinNames, docKey, newId } from './builtin.mjs';
import { findFlow, flows, freeName, lockFlows, newFlow, writeFlow, writeTemplates } from './flows.mjs';
import { FORMAT, OFFICE, packed } from './pack.mjs';
import { noteAll, replaceFlow } from './saving.mjs';
import { checkModules, fileName, fillFirmInfo, firmInfo, fullPath, nfc } from './store.mjs';
import { check, inFlow, putTemplate, use } from './templates.mjs';

const MOST = 300 << 20; // 解开以后最多这么大
const nodesOf = (f) => f.modules.flatMap((m) => m.nodes);
const ID = /^[\w-]{1,64}$/;
const WAYS = ['整张换掉', '另起名字', '不导入'];

// ---- 读 ----

const newer = (theirs) => {
  const [a, b] = [theirs, VERSION].map((v) => v.split('.').map(Number));
  const at = a.findIndex((x, i) => x !== b[i]);
  return at >= 0 && a[at] > b[at];
};
// 只取认得的几样，别的字段不看。
function nodeOf(n, files) {
  const { id, doc, title, conditional, choice, deadline, kinds, also, tpl, tplBase } = n;
  if (!ID.test(id)) throw new Error('节点没有编号');
  if (tpl && !files.has(nfc(tpl))) throw new Error(`《${title}》的模板不在包里`);
  return { id, doc: docKey(doc), title, conditional, choice, deadline, kinds, ...(Array.isArray(also) && { also: also.filter((x) => ID.test(x)) }), ...(tpl && { tpl: nfc(tpl), ...(typeof tplBase === 'string' && { tplBase }) }) };
}
function readAll(path) {
  const files = new Map();
  let total = 0;
  for (const { name, size, read } of openZip(path, true)) {
    if (!/^(清单\.json|(流程|自带图)\/\d+\/(流程\.json|模板\/[^/]+\.docx))$/.test(nfc(name))) throw new Error(`里面有不该有的文件「${name}」`);
    if (files.has(nfc(name))) throw new Error(`里面有两个「${name}」`);
    if ((total += size) > MOST) throw new Error('太大了');
    files.set(nfc(name), read());
  }
  if (!files.has('清单.json')) throw new Error('里面没有清单');
  const list = JSON.parse(files.get('清单.json'));
  if (!Number.isInteger(list.format) || !/^\d+\.\d+\.\d+$/.test(list.version) || !Array.isArray(list.contents)) throw new Error('清单读不懂');
  if (list.format > FORMAT || newer(list.version)) return { version: list.version };
  const items = list.contents.map(({ kind, dir }) => {
    const graph = JSON.parse(files.get(`${dir}/流程.json`) ?? 'null');
    if (!graph || !nfc(graph.name)) throw new Error('里面的流程读不出来');
    const words = new Map([...files].filter(([name]) => name.startsWith(`${dir}/模板/`)).map(([name, buf]) => [name.slice(dir.length + 1), buf]));
    const name = nfc(graph.name);
    if (kind === '自带') return { builtin: true, name, files: words, modules: [{ title: name, nodes: Object.entries(graph.templates).map(([doc, t]) => nodeOf({ ...t, id: newId(), doc }, words)) }] };
    if (!ID.test(graph.id)) throw new Error(`「${name}」没有编号`);
    const modules = checkModules(graph.modules.map((m) => ({ title: m.title, nodes: m.nodes.map((n) => nodeOf(n, words)) })), path);
    const ids = modules.flatMap((m) => m.nodes.map((n) => n.id));
    if (new Set(ids).size !== ids.length) throw new Error(`「${name}」里有编号重复的节点`);
    return { id: graph.id, name, files: words, modules };
  });
  if (!items.length) throw new Error('里面是空的');
  const office = Object.fromEntries(Object.keys(OFFICE).filter((key) => typeof list.firm?.[key] === 'string' && nfc(list.firm[key])).map((key) => [key, nfc(list.firm[key])]));
  return { items, office };
}
function readPack(input) {
  const path = fullPath(input);
  if (!existsSync(path)) throw new Error(`找不到：${path}`);
  if (statSync(path).isDirectory()) throw new Error(`这是一个文件夹，要一个 .流程包 文件：${path}`);
  let got;
  try {
    got = readAll(path);
  } catch (e) {
    throw new Error(`「${basename(path)}」不是流程包，或者坏了，什么都没有导入：${e instanceof SyntaxError || e instanceof TypeError ? '内容读不懂' : e.message}`);
  }
  if (!got.items) throw new Error(`这个流程包是更新的工作台（${got.version}）做的，这台是 ${VERSION}。请先更新工作台再导入，什么都没有导入`);
  return got;
}

// ---- 比 ----

// 本机的哪一张：编号一样的，或名称一样的。
const localOf = (item, all) => all.find((f) => f.id === item.id) ?? all.find((f) => f.name === item.name);
// 本机那份收拾成进包的样子再比：批注之类不算不同
const sameAs = (buf, flow, node) => {
  if (!buf || !node?.tpl) return !buf && !node?.tpl;
  try {
    return packed(readFileSync(join(flow.folder, node.tpl))).equals(buf);
  } catch {
    return false;
  }
};
function differ(item, local) {
  const pairs = nodesOf(item).map((n) => ({ n, was: inFlow(item, n, local) }));
  const titles = (list) => list.map((n) => n.title);
  const known = pairs.filter((x) => x.was);
  const stageOf = (f, n) => f.modules.find((m) => m.nodes.includes(n)).title;
  const marks = (f, n) => JSON.stringify([stageOf(f, n), !!n.conditional, n.choice ?? '', n.deadline ?? '']);
  const places = known.map((x) => nodesOf(local).indexOf(x.was));
  return {
    more: titles(pairs.filter((x) => !x.was).map((x) => x.n)),
    less: titles(nodesOf(local).filter((n) => !pairs.some((x) => x.was === n))),
    renamed: known.filter(({ n, was }) => was.title !== n.title).map(({ n, was }) => `${was.title} → ${n.title}`),
    marked: titles(known.filter(({ n, was }) => marks(item, n) !== marks(local, was)).map((x) => x.n)),
    ...(places.some((x, i) => x < places[i - 1]) && { order: true }),
    changed: titles(known.filter(({ n, was }) => !sameAs(item.files.get(n.tpl), local, was)).map((x) => x.n)),
  };
}
// 一张里的每份模板：检查结果，和要不要律师点头才用（像办过的成品、本机给自带图换过的）。own 是本机的同一个节点。
function templates(item, at, flow) {
  return nodesOf(item).filter((n) => n.tpl).map((n) => {
    const own = flow && (item.builtin ? nodesOf(flow).find((x) => n.doc && x.doc === n.doc) : inFlow(item, n, flow));
    const one = { key: `${at}/${item.builtin ? n.doc : n.id}`, title: n.title, file: basename(n.tpl), node: n, own };
    if (item.builtin && !own) return { ...one, bad: '这台电脑自带的图里没有这一份，用不上' };
    const same = own?.tpl && sameAs(item.files.get(n.tpl), flow, own);
    if (same) return { ...one, same };
    try {
      const got = check(item.files.get(n.tpl), n, []);
      const ask = [item.builtin && own.tpl && '你已经换过自己的一份', got.finished && '像是办过的成品，里面可能有旧案的内容'].filter(Boolean).join('；');
      return { ...one, got, ...(ask && { ask }) };
    } catch (e) {
      return { ...one, bad: `打不开：${e.message}` };
    }
  });
}
function compare({ items }) {
  const all = flows();
  return items.map((item, i) => {
    const flow = item.builtin ? builtinNames.includes(item.name) && findFlow(item.name) : localOf(item, all);
    return { item, flow, templates: templates(item, i, flow), ...(!item.builtin && flow && { differ: differ(item, flow) }) };
  });
}
// 包里有什么、和本机的差别。什么都不写。
export function lookInto(path) {
  const got = readPack(path);
  const list = compare(got).map(({ item, flow, templates: all, differ: d }) => ({
    name: item.name, ...(item.builtin ? { builtin: true } : { id: item.id, nodes: nodesOf(item).length }),
    templates: all.map(({ node, own, ...x }) => x), ...(d && { local: flow.name, differ: d }),
  }));
  return { list, ...(Object.keys(got.office).length && { office: got.office, blank: blankIn(got.office) }) };
}
// 包里的律所信息，本机还空着的那几项。填过的不盖。
const blankIn = (office) => Object.keys(office).filter((key) => !firmInfo()[key]);

// ---- 写 ----

const isFlow = (item, key) => [item.id, item.name].includes(nfc(key));
const isTemplate = (t, key) => [t.key, t.title].includes(nfc(key));

// choices 一张一条 { flow, way, name }，撞上本机的才必须给。take 是要律师点头才用的模板里，他点了头的（key 或文书名称）。firm 是要不要采用包里的律所信息，本机有空着的项才问。
export const importPack = (path, { choices = [], take = [], firm: adopt }) => lockFlows(() => {
  const got = readPack(path);
  const found = compare(got);
  const blank = blankIn(got.office).length > 0;
  if (blank && adopt === undefined) throw new Error('包里带着律所信息，本机有空着的项。请律师定采用还是不用，写进 firm。没有导入');
  const mine = found.filter((x) => !x.item.builtin);
  const odd = choices.find((c) => !WAYS.includes(c.way) || !mine.some((x) => isFlow(x.item, c.flow)));
  if (odd) throw new Error(`包里没有「${odd.flow}」，或没说清怎么办（${WAYS.join('、')}）。没有导入`);
  const asked = found.flatMap((x) => x.templates).filter((t) => t.ask);
  for (const key of take) {
    const hits = asked.filter((t) => isTemplate(t, key)).length;
    if (hits !== 1) throw new Error(`${hits ? `有 ${hits} 份都叫「${key}」，写列出的编号` : `「${key}」不在要点头的模板里`}。没有导入`);
  }
  const wanted = (t) => t.got && (!t.ask || take.some((key) => isTemplate(t, key)));

  // 先把每一张怎么办、叫什么都定下来，有一样不行就一样都不写
  const plan = mine.map(({ item, flow, templates: list }) => {
    const choice = choices.find((c) => isFlow(item, c.flow));
    if (flow && !choice) throw new Error(`本机已有「${flow.name}」。请律师定：整张换掉，还是另起名字。没有导入`);
    const way = choice?.way ?? '导入';
    if (way === '整张换掉' && !flow) throw new Error(`本机没有「${item.name}」，没有可换的。没有导入`);
    const taken = flows().some((f) => f.name === item.name && f.id !== flow?.id);
    const name = way === '不导入' ? '' : way === '整张换掉' ? (taken ? flow.name : item.name) : freeName(way === '另起名字' ? choice.name : item.name);
    return { item, flow, list, way, name };
  }).filter((x) => x.way !== '不导入');
  const twice = (values) => values.find((x, i) => values.indexOf(x) !== i);
  const same = twice(plan.map((x) => x.name)) ?? twice(plan.filter((x) => x.way === '整张换掉').map((x) => x.flow.name));
  if (same) throw new Error(`有两张都要叫「${same}」，或都要换掉它。请给一张另起名字。没有导入`);
  const swaps = found.filter((x) => x.item.builtin && x.templates.some(wanted));
  const broken = swaps.find((x) => x.flow.broken);
  if (broken) throw new Error(`给自带的「${broken.flow.name}」配的模板读不出来：${broken.flow.folder}。没有导入`);
  const adopting = blank && adopt;
  if (!plan.length && !swaps.length && !adopting) return '没有要导入的，什么都没有变';

  const done = [];
  const step = (title, work) => {
    try {
      done.push(work());
    } catch (e) {
      throw new Error(`${done.map((x) => `${x}。`).join('')}${title}没有导入：${e.message}`);
    }
  };
  for (const { item, flow, list, way, name } of plan) step(`「${name}」`, () => bring(item, name, way === '整张换掉' && flow, list.filter((t) => t.same || wanted(t))));
  for (const { item, flow, templates: list } of swaps) step(`给「${item.name}」配的模板`, () => swapBuiltin(item, flow, list.filter(wanted)));
  if (adopting) step('律所信息', () => `律所信息填上了空着的${fillFirmInfo(got.office).map((key) => OFFICE[key]).join('、')}，原来填过的没动`);
  const without = found.flatMap((x) => x.templates).filter((t) => !t.same && !wanted(t) && plan.concat(swaps).some((x) => (x.list ?? x.templates).includes(t))).map((t) => `《${t.title}》`);
  return [...done, without.length && `包里${without.join('')}的模板没有用，本机原来有的照旧`].filter(Boolean).join('；');
});

// 存成一张新的，或换掉本机的 old：编号用本机的，在办案件照旧对得上；包里那份没用的，仍用本机原来的。流程.json 最后才写，写完以前谁也看不到它。
function bring(item, name, old, list) {
  const fresh = newFlow(name);
  const taken = flows().some((f) => f.id === item.id);
  const next = { ...fresh, id: old ? old.id : taken ? fresh.id : item.id, modules: structuredClone(item.modules) };
  try {
    mkdirSync(join(next.folder, '模板'), { recursive: true });
    for (const n of nodesOf(next)) {
      const t = list.find((x) => x.node.id === n.id);
      const was = n.tpl && !t && old && inFlow(next, n, old);
      if (t) n.tpl = putTemplate(next, [], fileName(basename(n.tpl)), packed(item.files.get(t.node.tpl)));
      else {
        delete n.tpl;
        delete n.tplBase;
        const own = was?.tpl && join(old.folder, was.tpl);
        if (own && existsSync(own)) Object.assign(n, { tpl: putTemplate(next, [], basename(own), readFileSync(own)), ...(was.tplBase && { tplBase: was.tplBase }) });
      }
    }
    if (old) return replaceFlow(old, next);
    writeFlow(next);
  } catch (e) {
    rmSync(next.folder, { recursive: true, force: true });
    throw e;
  }
  return `已导入「${name}」，${nodesOf(next).length} 个节点，${list.length} 份模板`;
}
function swapBuiltin(item, flow, list) {
  noteAll(flow, list.map((t) => t.own));
  for (const { own, node, file } of list) {
    use(flow, own, { file: fileName(file), buf: packed(item.files.get(node.tpl)) });
    if (node.tplBase) own.tplBase = node.tplBase;
  }
  writeTemplates(flow);
  return `给自带的「${flow.name}」配上了 ${list.length} 份模板：${list.map((t) => `《${t.own.title}》`).join('')}`;
}
