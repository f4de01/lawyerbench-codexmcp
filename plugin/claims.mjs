// 办到一半的案件：导入的材料里，哪些是图上某一份的成品。模型认出来先记着，律师确认了才算完成。
// 成品复制进「文书」，材料里那份不动；认错了改回未出，材料照旧。
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, dirname, extname, join } from 'node:path';
import { markBlanks, openDocx, rows, saveDocx, yellowList } from './docx.mjs';
import { allFiles, filesIn } from './evidence.mjs';
import { fixPath } from './names.mjs';
import { DOCS, docFile, fileName, keepWritten, moveInto, nfc, shelve } from './store.mjs';

const nodesOf = (c) => c.modules.flatMap((m) => m.nodes.map((n) => ({ m, n })));

// 几份里选一份的，已经有一份了。
export function guard(m, node) {
  const chosen = node.choice && m.nodes.find((n) => n !== node && n.choice === node.choice && n.state !== 'todo');
  if (chosen) throw new Error(`这几份只出一份，已选过《${chosen.title}》。要换，先把它改回未出`);
}

function material(c, input) {
  const plain = (s) => nfc(s).replaceAll('\\', '/').replace(/^(\.\/)?((待分类|材料)\/)?/, '');
  const names = [input, fixPath(nfc(input))].map(plain); // 模型手里可能还是改名前的乱码
  const hit = filesIn(c, ['材料']).find((f) => names.includes(plain(f.name)));
  if (!hit) throw new Error(`「材料」里没有 ${input}`);
  return hit;
}

const readWord = (path) => {
  try {
    return openDocx(readFileSync(path));
  } catch (e) {
    throw new Error(`${basename(path)} 打不开：${e.message}`);
  }
};
const isWord = (path) => /\.docx$/i.test(path);

// 模型认出来的，记在节点上等律师确认。同一份有几个版本的都记着，由律师选。
export function propose(c, m, node, { path, note, unsure }) {
  if (node.state !== 'todo') throw new Error(`《${node.title}》已经有了，没有再认`);
  const f = material(c, path);
  if (!docFile(`${DOCS}/x${extname(f.name).toLowerCase()}`)) throw new Error(`${f.name} 不是 Word、PDF 或图片，不能当成品`);
  if (node.refused?.includes(f.name)) throw new Error(`律师说过 ${f.name} 不是《${node.title}》的成品`);
  let left = 0;
  if (isWord(f.path)) {
    const doc = readWord(f.path);
    markBlanks(doc);
    left = yellowList(doc).length;
  }
  node.maybe = [...(node.maybe ?? []).filter((x) => x.path !== f.name),
    { path: f.name, ...(nfc(note) && { note: nfc(note).slice(0, 60) }), ...(left && { left }), ...(unsure === true && { unsure: true }) }];
}
// 只有一个版本、又没有疑问的，才能一次全部确认。
export const clear = (n) => n.maybe?.length === 1 && !n.maybe[0].left && !n.maybe[0].unsure;

// 律师确认了。Word 里还空着的地方标黄，和工作台自己写的一样，处理完才算完成。
export function claim(c, m, node, path) {
  if (node.state !== 'todo') throw new Error(`《${node.title}》已经有了。要换，先改回未出`);
  guard(m, node);
  const f = material(c, path);
  const file = [DOCS, fileName(m.title), `${fileName(node.title)}${extname(f.name).toLowerCase()}`].join('/');
  if (!docFile(file)) throw new Error(`${f.name} 不是 Word、PDF 或图片，不能当成品`);
  let body = readFileSync(f.path);
  let lines;
  if (isWord(f.path)) {
    const doc = readWord(f.path);
    if (markBlanks(doc)) body = saveDocx(doc);
    lines = rows(doc);
  }
  const target = join(c.folder, ...file.split('/'));
  mkdirSync(dirname(target), { recursive: true });
  if (existsSync(target) && !readFileSync(target).equals(body)) shelve(c, m, node, target);
  const tmp = join(dirname(target), `.${process.pid}.tmp`);
  writeFileSync(tmp, body);
  moveInto(tmp, target);
  if (lines) keepWritten(c.folder, file, lines); // 以后看得出律师又改了哪里
  reset(node);
  delete node.skip;
  Object.assign(node, { file, from: f.name });
}
export function claimAll(c) {
  const done = { titles: [], failed: [] };
  for (const { m, n } of nodesOf(c).filter((x) => clear(x.n))) {
    try {
      claim(c, m, n, n.maybe[0].path);
      done.titles.push(n.title);
      n.state = 'done'; // 几份里选一份的，后面那份要看得到
    } catch (e) {
      done.failed.push(`《${n.title}》${e.message}`);
    }
  }
  return done;
}
function reset(node) {
  for (const key of ['file', 'from', 'hash', 'on', 'used', 'maybe', 'elsewhere']) delete node[key];
}
// 没有文件，律师说在别处办好了。
export function elsewhere(m, node) {
  if (node.state !== 'todo') throw new Error(`《${node.title}》已经有了。要换，先改回未出`);
  if (node.maybe) throw new Error(`《${node.title}》有等确认的文件：${node.maybe.map((x) => x.path).join('、')}。是其中一份的，用 file 指明；都不是的，先改回未出`);
  guard(m, node);
  reset(node);
  delete node.skip;
  node.elsewhere = true;
}
// 改回未出，也用来撤回认错的：文件留着，同一个文件不再认成这一份。
export function undo(node) {
  const wrong = [node.from, ...(node.maybe ?? []).map((x) => x.path)].filter(Boolean);
  if (wrong.length) node.refused = [...new Set([...(node.refused ?? []), ...wrong])];
  reset(node);
}

// ---- 给律师和模型看的 ----

const about = (x) => `${x.path}${[x.note, x.left && `还有 ${x.left} 处空着或标黄`, x.unsure && '拿不准'].filter(Boolean).map((s) => `，${s}`).join('')}`;
export const maybeText = (n) => `《${n.title}》：${n.maybe.map(about).join('；或 ')}`;
export function pendingText(c) {
  const all = nodesOf(c).map(({ n }) => n).filter((n) => n.maybe);
  const [sure, ask] = [all.filter(clear), all.filter((n) => !clear(n))];
  return [
    sure.length && `认出已经办好的 ${sure.length} 份，等律师确认（面板上点「全部对」；律师说都对，就调 import_files 给 accept）：\n${sure.map((n) => `- ${maybeText(n)}`).join('\n')}`,
    ask.length && `这几份要律师逐个定（有几个版本、没办完或拿不准。定了用 edit_node 的 state、file）：\n${ask.map((n) => `- ${maybeText(n)}`).join('\n')}`,
  ].filter(Boolean).join('\n');
}

// 文件名和节点名对得上、还没认过的。只是提醒模型去看，不算认出。
const core = (s) => nfc(s).replace(/\.[^.]+$/, '').replace(/[^\p{L}]/gu, '');
export function hints(c, node) {
  const files = allFiles(c).filter((f) => f.kind === '材料').map((f) => ({ name: f.name, core: core(basename(f.name)) }));
  return nodesOf(c).filter(({ n }) => (!node || n === node) && n.state === 'todo' && !n.maybe && !n.skip).flatMap(({ n }) => {
    const want = core(n.title);
    return files.filter((f) => !n.refused?.includes(f.name) && want && (f.core.includes(want) || (f.core.length >= 4 && want.includes(f.core)))).map((f) => ({ title: n.title, path: f.name }));
  });
}
export const hintText = (list) => list.length && `这些材料的名字像图上已办好的文书，看过内容确是成品的，用 import_files 的 files 带 node 报上来，请律师确认：\n${list.slice(0, 20).map((h) => `- ${h.path}：《${h.title}》？`).join('\n')}`;
