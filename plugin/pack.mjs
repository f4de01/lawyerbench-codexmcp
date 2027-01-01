// 流程包：把几张「我的流程」、给自带图配的模板合成一个文件，交给别的电脑导入。里面是压缩的，后缀不用 .zip，免得被解压弄坏。
// 清单.json 写着装了什么；每张流程、每张配过模板的自带图各一个文件夹：流程.json 和「模板」。
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, join } from 'node:path';
import { VERSION, builtinNames, docOf } from './builtin.mjs';
import { everyRow, hiddenRows, openDocx, saveDocx, scrub, zip } from './docx.mjs';
import { findFlow, lockFlows } from './flows.mjs';
import { CASES, everyCase, fileName, firmInfo } from './store.mjs';
import { partiesOf, toldBy } from './templates.mjs';

export const FORMAT = 1;
export const EXPORTS = join(CASES, '导出的流程包');
const ALWAYS = new Date('2000-01-01'); // 同一份模板，什么时候导出都一个样，比得出改没改
const nodesOf = (f) => f.modules.flatMap((m) => m.nodes);
const json = (data) => Buffer.from(`${JSON.stringify(data, null, 2)}\n`);

// 进包的那份 Word：批注、修订、作者这些看不见的都去掉，所以查到的就是对方拿到的。
export const packed = (buf) => saveDocx(scrub(openDocx(buf)), ALWAYS);

// 已经知道的名字：本所的人，各个案件的当事人、案号。姓名单看认不出来，要对着找。
const knownNames = () => [...new Set([...Object.values(firmInfo()).flat().flatMap((x) => [x?.name, x?.phone]).filter((x) => x?.length > 1), ...everyCase().cases.flatMap(partiesOf)])];
// 一张流程里要带走的。只带图、模板、材料种类：换过的上一份、替哪个案件留过，都不带。
function contents(flow, known) {
  const files = new Map();
  const [lost, seen] = [[], new Set()];
  const look = (rows) => [...toldBy(rows), ...known.filter((x) => rows.some((row) => row.includes(x)))].forEach((x) => seen.add(x));
  // 包里的文件名要在哪台电脑上都放得下；两个节点可能用同一份
  const names = new Map();
  const nameIn = (tpl) => {
    const stem = fileName(basename(tpl).replace(/\.docx$/i, ''));
    const used = [...names.values()].map((x) => x.toLowerCase());
    for (let i = 1; !names.has(tpl); i++) {
      const name = `模板/${stem}${i > 1 ? `（${i}）` : ''}.docx`;
      if (!used.includes(name.toLowerCase())) names.set(tpl, name);
    }
    return names.get(tpl);
  };
  const take = ({ id, doc, title, conditional, choice, deadline, kinds, also, tpl, tplBase }) => {
    look([title, choice ?? '', deadline ?? '']);
    const node = { id, doc, title, conditional, choice, deadline, kinds, also };
    if (!tpl) return node;
    try {
      const buf = packed(readFileSync(join(flow.folder, tpl)));
      const doc = openDocx(buf);
      look([basename(tpl, '.docx'), ...everyRow(doc), ...hiddenRows(doc)]);
      files.set(nameIn(tpl), buf);
      return { ...node, tpl: nameIn(tpl), tplBase };
    } catch {
      lost.push(title);
      return node;
    }
  };
  const modules = flow.modules.map((m) => ({ title: m.title, nodes: m.nodes.map(take) }));
  look([flow.name, ...modules.map((m) => m.title)]);
  // 日期、金额放在后面：要紧的是名称、案号、电话
  const minor = (x) => /^[\d,.]+万?元$|^\d+年/.test(x);
  return { flow, modules, files, lost, seen: [...seen].sort((a, b) => minor(a) - minor(b)) };
}

// 律所信息只带这四项；负责人、团队成员、联系人不带。
export const OFFICE = { name: '律所名称', address: '地址', phone: '电话', postcode: '邮编' };
export const officeNow = () => {
  const now = firmInfo();
  const given = Object.fromEntries(Object.keys(OFFICE).filter((key) => now[key]).map((key) => [key, now[key]]));
  return Object.keys(given).length ? given : undefined;
};
function gather({ flows = [], builtin }) {
  const mine = [...new Map(flows.map(findFlow).map((f) => [f.id, f])).values()];
  const ready = mine.find((f) => f.builtin);
  if (ready) throw new Error(`「${ready.name}」是自带的，对方电脑上也有，不用导出。只带给它换过的模板，用 builtin`);
  const swapped = builtin ? builtinNames.map(findFlow).map((f) => ({ ...f, modules: f.modules.map((m) => ({ ...m, nodes: m.nodes.filter((n) => n.tpl) })).filter((m) => m.nodes.length) })) : [];
  const unread = swapped.find((f) => f.broken);
  if (unread) throw new Error(`给自带的「${unread.name}」配的模板读不出来，没有导出：${unread.folder}`);
  const given = swapped.filter((f) => nodesOf(f).length);
  if (!mine.length && !given.length) throw new Error(builtin ? '还没有给自带图配过模板，没有可导出的' : '一张都没有选，没有导出。选一张或几张我的流程，或「给自带图配的模板」');
  const known = knownNames();
  return [...mine, ...given].map((f) => contents(f, known));
}
// ready 是没带模板、对方照用自带那份的
const show = ({ flow, modules, files, lost, seen }) => ({ name: flow.name, ...(flow.builtin ? { builtin: true } : { id: flow.id, nodes: nodesOf(flow).length, ready: nodesOf({ modules }).filter((n) => !n.tpl && docOf(n).template).length }), templates: files.size, lost, seen });

// 会装进去什么，模板里认得出哪些公司、律所、案号、电话。还不写。
export const planPack = (what) => ({ list: gather(what).map(show) });

// 写出流程包，回装了什么、存在哪里。同名的不覆盖。
export const writePack = (what) => lockFlows(() => {
  const all = gather(what);
  const firm = what.firm ? officeNow() : undefined;
  const files = new Map();
  const list = all.map(({ flow, modules, files: words }, i) => {
    const dir = `${flow.builtin ? '自带图' : '流程'}/${i + 1}`;
    const graph = flow.builtin
      ? { name: flow.name, templates: Object.fromEntries(modules.flatMap((m) => m.nodes).filter((n) => n.tpl).map(({ doc, title, tpl, tplBase }) => [doc, { title, tpl, tplBase }])) }
      : { id: flow.id, name: flow.name, modules };
    files.set(`${dir}/流程.json`, json(graph));
    for (const [name, buf] of words) files.set(`${dir}/${name}`, buf);
    return { kind: flow.builtin ? '自带' : '我的', ...(flow.id && { id: flow.id }), name: flow.name, dir };
  });
  const names = all.map(({ flow }) => flow).filter((f) => !f.builtin).map((f) => f.name);
  const items = names.length + (names.length < all.length);
  const title = `${fileName(names[0] ?? '给自带图配的模板')}${items > 1 ? ` 等 ${items} 项` : ''}`;
  mkdirSync(EXPORTS, { recursive: true });
  const pathOf = (i) => join(EXPORTS, `${title}${i > 1 ? `（${i}）` : ''}.流程包`);
  let i = 1;
  while (existsSync(pathOf(i))) i++;
  writeFileSync(pathOf(i), zip(new Map([['清单.json', json({ format: FORMAT, version: VERSION, contents: list, firm })], ...files])), { flag: 'wx' });
  return { path: pathOf(i), list: all.map(show) };
});
