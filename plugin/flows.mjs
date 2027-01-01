// 「我的流程」：律师自己存下的流程图，连同每个节点的模板。每张一个文件夹，放在用户目录里，更新插件盖不到：
// 流程.json 是图，和案件里的图一个样，节点的 tpl 指着旁边「模板」里的文件；「上一版」是覆盖以前留的底。
import { copyFileSync, existsSync, mkdirSync, readdirSync, renameSync, rmSync } from 'node:fs';
import { join } from 'node:path';
import { builtinGraph, builtinNames, identify, newId } from './builtin.mjs';
import { OLD_GRAPHS, ROOT, checkModules, everyCase, fileName, locked, nfc, readJson, tplOf, updateIn, writeJson } from './store.mjs';

const FLOWS = join(ROOT, '我的流程');
const OVER = join(ROOT, '自带图的模板');
const FILE = '流程.json';
const BACKUP = '上一版';
const MOVED = join(FLOWS, '搬过来的旧图.json');

const jsons = (dir) => (existsSync(dir) ? readdirSync(dir).filter((f) => f.endsWith('.json') && !f.startsWith('.')) : []);
// 0.4 存下的图在另一个文件夹里，没有模板：服务启动时各搬一份过来，原文件不动。搬过的记下来，以后删了、改了名都不再搬。
export function bringOld() {
  const todo = () => jsons(OLD_GRAPHS).filter((f) => !(existsSync(MOVED) ? readJson(MOVED) : []).includes(f));
  if (!todo().length) return;
  try {
    locked(MOVED, () => {
      for (const f of todo()) {
        const name = nfc(f.slice(0, -5));
        let modules;
        try {
          const old = readJson(join(OLD_GRAPHS, f));
          modules = checkModules(identify({ modules: old.modules ?? old }).modules);
        } catch { /* 读不出来的也记下，不再试 */ }
        if (modules && !scan().some((x) => x.name === name)) writeFlow({ ...newFlow(name), modules });
        writeJson(MOVED, [...(existsSync(MOVED) ? readJson(MOVED) : []), f]);
      }
    }, 5);
  } catch { /* 别的进程正在搬，或文件夹写不进去：下次再搬 */ }
}
// flow 标明它不是案件；别的字段和案件一样，所以取模板、改图用的是同一套。
const folders = () => (existsSync(FLOWS) ? readdirSync(FLOWS, { withFileTypes: true }).filter((d) => d.isDirectory() && existsSync(join(FLOWS, d.name, FILE))).map((d) => join(FLOWS, d.name)) : []);
const scan = () => folders().flatMap((folder) => {
  try {
    const { modules, ...rest } = readJson(join(folder, FILE));
    return [{ ...rest, flow: true, folder, modules: checkModules(modules, folder) }];
  } catch {
    return [];
  }
});
export const flows = () => scan().sort((a, b) => a.name.localeCompare(b.name, 'zh-CN', { numeric: true }));
// 流程.json 读不出来的那几个文件夹
export function brokenFlows() {
  const good = scan().map((f) => f.folder);
  return [...folders().filter((folder) => !good.includes(folder)), ...builtinNames.map(builtinFlow).filter((f) => f.broken).map((f) => f.folder)];
}
const templatesFor = (folder) => (existsSync(join(folder, FILE)) ? readJson(join(folder, FILE)).templates ?? {} : {});
// 自带的图，连同律师给它配的模板。图每次从插件里取，照旧收更新；律师配的另存一个文件夹，照文书键记着 tpl。
function builtinFlow(name) {
  const ready = builtinGraph(name);
  if (!ready) return undefined;
  const folder = join(OVER, name);
  let own = {};
  let broken;
  try {
    own = templatesFor(folder);
  } catch {
    broken = true; // 照自带的办，但要说出来；也不往里写，免得把别的几份盖掉
  }
  return { name, flow: true, builtin: true, folder, ...(broken && { broken }), modules: checkModules(ready.map((m) => ({ ...m, nodes: m.nodes.map((n) => ({ ...n, ...own[n.doc] })) })), folder) };
}
// 案件的图来自哪一张。没有来源的、那张已经不在的，回空。
export const flowOf = ({ source }) => (source?.kind === '我的' ? flows().find((f) => f.id === source.id) : source && builtinFlow(source.name));

// 给名称或 id。自带的也认，没有 id；和自带的同名的（手工放进来的），按名称找到的是自带的。
export function findFlow(key) {
  const want = nfc(key);
  if (!want) throw new Error('说明是哪一张流程');
  const all = flows();
  const byId = all.find((f) => f.id === want);
  const flow = byId ?? builtinFlow(want) ?? all.find((f) => f.name === want);
  if (!flow) throw new Error(`没有叫「${want}」的流程。现有：${[...builtinNames, ...all.map((f) => f.name)].join('、')}`);
  return flow;
}
// 新起的名称：不能空，不能和自带的、别的流程重名。
export function freeName(name, self) {
  const want = nfc(name);
  if (!want) throw new Error('名称不能为空');
  fileName(want); // 全是符号的，在这里就拒绝
  if (want.length > 80) throw new Error('名称太长，最多 80 个字');
  if (builtinNames.includes(want)) throw new Error(`「${want}」是自带的图，请换个名称`);
  if (flows().some((f) => f.name === want && f.id !== self?.id)) throw new Error(`已有叫「${want}」的流程，换个名称`);
  return want;
}
export function newFlow(name) {
  return { id: newId(), name: nfc(name), flow: true, folder: freeFolder(name), modules: [] };
}
function freeFolder(name) {
  for (let i = 1; ; i++) {
    const folder = join(FLOWS, `${fileName(name)}${i > 1 ? `（${i}）` : ''}`);
    if (!existsSync(folder)) return folder;
  }
}
// 给自带图配的模板。别的版本的插件才有的文书，原来记着的不动。
export function writeTemplates({ folder, name, broken, modules }) {
  if (broken) throw new Error(`给自带的「${name}」配的模板读不出来，没有改：${join(folder, FILE)}`);
  const templates = templatesFor(folder);
  for (const n of modules.flatMap((m) => m.nodes)) {
    if (n.tpl || n.tplOld) templates[n.doc] = tplOf(n);
    else delete templates[n.doc];
  }
  writeJson(join(folder, FILE), { version: 1, templates });
}
export function writeFlow({ folder, flow, ...rest }) {
  mkdirSync(join(folder, '模板'), { recursive: true });
  writeJson(join(folder, FILE), { version: 1, ...rest, modules: rest.modules.map((m) => ({ ...m, nodes: m.nodes.map(({ state, yellow, ...n }) => n) })) });
}
// 换成和 from 里一样的文件。不用 cpSync：Windows 的 Node 22 遇到中文路径会整个退出，连错都不报。
function copyFiles(from, to) {
  mkdirSync(to, { recursive: true });
  const files = (dir) => readdirSync(dir, { withFileTypes: true }).filter((x) => x.isFile()).map((x) => x.name);
  for (const f of files(to)) rmSync(join(to, f), { force: true });
  if (existsSync(from)) for (const f of files(from)) if (!f.startsWith('~$')) copyFileSync(join(from, f), join(to, f));
}
// 覆盖以前留一份底，只留最近一份。
export function backUp({ folder }) {
  const old = join(folder, BACKUP);
  copyFiles(join(folder, '模板'), join(old, '模板'));
  copyFileSync(join(folder, FILE), join(old, FILE));
}
// 改我的流程的，从查重名到写完都在这里面。里面可以再改案件，反过来不行：会互相等。
export const lockFlows = (work, tries) => locked(join(FLOWS, '流程'), work, tries);

// ---- 现成的图：自带的和我的 ----

// 给案件用的图：不带模板，模板用的时候到来源那里现取。
export function readGraph(key) {
  const { id, name, modules } = findFlow(key);
  return { modules: checkModules(modules), source: id ? { kind: '我的', id, name } : { kind: '自带', name } };
}
// 案件的来源现在的样子；那张已经不在了的报错。
export function readSource({ kind, id, name }) {
  if (kind === '自带') return readGraph(name);
  const flow = flows().find((f) => f.id === id);
  if (!flow) throw new Error(`来源「${name}」已经不在了，恢复不了`);
  return readGraph(id);
}

// ---- 改名、复制 ----

// 要改的那一张，自带的不行
export function ownFlow(key) {
  const flow = findFlow(key);
  if (flow.builtin) throw new Error(`「${flow.name}」是自带的，不能改。可以先复制一张`);
  return flow;
}
// 流程改了名，用它的案件里记的也改。
export function tellCases({ id, name }) {
  for (const c of everyCase().cases.filter((x) => x.source?.id === id && x.source.name !== name)) {
    try {
      updateIn(c.folder, (now) => { now.source.name = name; });
    } catch { /* 案件认的是 id，名称旧了不碍事 */ }
  }
}
export const renameFlow = (key, name) => lockFlows(() => {
  const flow = ownFlow(key);
  const next = { ...flow, name: freeName(name, flow) };
  writeFlow(next);
  try {
    if (fileName(next.name) !== fileName(flow.name)) renameSync(flow.folder, freeFolder(next.name));
  } catch { /* 里面的 Word 正开着：名称已经改了，文件夹叫什么不要紧 */ }
  tellCases(next);
  return { id: flow.id, said: `「${flow.name}」已改名为「${next.name}」` };
});
export const createFlow = (name) => lockFlows(() => {
  const flow = { ...newFlow(freeName(name)), modules: [{ title: '第一阶段', nodes: [] }] };
  writeFlow(flow);
  return { id: flow.id, said: `已新建我的流程「${flow.name}」` };
});
// 自带的也能复制，得到一张能改的。
export const copyFlow = (key, name) => lockFlows(() => {
  const flow = findFlow(key);
  const names = flows().map((f) => f.name);
  const spare = (i = 1) => {
    const want = `${flow.name.slice(0, 70)}（副本${i > 1 ? ` ${i}` : ''}）`;
    return names.includes(want) ? spare(i + 1) : want;
  };
  const made = newFlow(freeName(name ?? spare()));
  copyFiles(join(flow.folder, '模板'), join(made.folder, '模板'));
  writeFlow({ ...made, modules: flow.modules });
  return { id: made.id, again: !flow.builtin, said: !flow.builtin ? `已复制成「${made.name}」，连同模板` : `已存为我的流程「${made.name}」，自带的「${flow.name}」不变` };
});
// 放我的流程的文件夹，没有就建好，律师好打开看。
export function flowsFolder() {
  mkdirSync(FLOWS, { recursive: true });
  return FLOWS;
}
