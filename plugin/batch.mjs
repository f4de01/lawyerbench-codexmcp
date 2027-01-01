// 一次给一批模板：几个文件、一个文件夹或一个 .zip，按名称对到各个节点，不用模型。
import { mkdirSync, mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { changeFlowTemplates, changeTemplates } from './saving.mjs';
import { listSources, nfc } from './store.mjs';
import { atSource, pick, WORD } from './templates.mjs';

const MOST = 300;

// 读这一批。压缩包里的先解到临时文件夹，用完就删。只看 Word，其余的数一数。
function withFiles(c, sources, work) {
  if (!Array.isArray(sources) || !sources.length) throw new Error('sources 要是一个列表，写文件、文件夹或 .zip 的完整路径');
  const all = listSources(c, sources);
  const words = all.filter((f) => WORD.test(f.name));
  if (words.length > MOST) throw new Error(`里面有 ${words.length} 份 Word，一次最多 ${MOST} 份，请给小一点的文件夹`);
  const temp = mkdtempSync(join(tmpdir(), 'lawyerbench-batch-'));
  try {
    return work(words.map(({ name, path, write }) => {
      if (path) return { name, path };
      try {
        const to = join(temp, ...name.split('/'));
        mkdirSync(dirname(to), { recursive: true });
        write(to);
        return { name, path: to };
      } catch (e) {
        return { name, why: e.message };
      }
    }), all.length - words.length);
  } finally {
    rmSync(temp, { recursive: true, force: true });
  }
}

// 比名称时不看扩展名、开头的编号、空格和标点；plain 连括号里的适用说明也不看。
const NUMBER = /^(附件|附|表|第)?\s*[（(]?[\d０-９一二三四五六七八九十]+([-－.．][\d０-９]+)*\s*(号|[）)、.．:：_\-—]|\s)+/u;
const core = (name) => {
  const text = nfc(name).split('/').pop().replace(WORD, '');
  const rest = text.replace(NUMBER, '').trim();
  return (rest || text).normalize('NFKC').replace(/[\s_\-—、，。.《》「」]/g, '');
};
const plain = (name) => core(nfc(name).split('/').pop().replace(/[（(][^（）()]*[）)]/g, ''));
const pairsOf = (s) => new Set([...s].slice(1).map((ch, i) => [...s][i] + ch));
// 0 到 1，有多像；一个整个在另一个里的也算像。
function likeness(a, b) {
  if (Math.min(a.length, b.length) >= 3 && (a.includes(b) || b.includes(a))) return 0.9;
  const [inA, inB] = [pairsOf(a), pairsOf(b)];
  return inA.size + inB.size ? (2 * [...inA].filter((pair) => inB.has(pair)).length) / (inA.size + inB.size) : 0;
}
// 每个文件对到哪个节点：一对一的才算对上，先认整个名称，再认去掉括号的。其余的猜一个最像的，或者没有。
function align(c, files) {
  const names = c.modules.flatMap((m) => m.nodes).map((node) => ({ node, titles: [node.title, node.doc].filter(Boolean) }));
  const sure = new Map();
  for (const same of [core, plain]) {
    const taken = new Set(sure.values());
    const only = []; // 只对得上一个节点的。已有主的节点也算数：剩下的那个不能因为只剩它就算对上
    for (const f of files.filter((x) => !sure.has(x))) {
      const hits = names.filter(({ titles }) => titles.some((t) => same(t) === same(f.name)));
      if (hits.length === 1 && !taken.has(hits[0].node)) only.push([f, hits[0].node]);
    }
    for (const [f, node] of only) if (only.filter(([, other]) => other === node).length === 1) sure.set(f, node);
  }
  return new Map(files.map((f) => [f, sure.has(f) ? { sure: sure.get(f) } : { guess: closest(names, f.name) }]));
}
// 名称最像的节点；差不多的看括号里的。都不像就没有。
function closest(names, file) {
  const score = (title) => {
    const [a, b] = [plain(title), plain(file)];
    const near = a === b ? 1 : likeness(a, b);
    return near < 0.4 ? 0 : near + likeness(core(title), core(file)) / 10;
  };
  const scored = names.map(({ node, titles }) => ({ node, score: Math.max(...titles.map(score)) })).sort((a, b) => b.score - a.score);
  return scored[0]?.score ? scored[0].node : undefined;
}

// 对照：对上的、拿不准的（带猜的节点）、没对上的、像办过的成品的、用不了的。什么都不改。
export function compare(c, sources) {
  return withFiles(c, sources, (files, others) => {
    const made = { matched: [], unsure: [], none: [], finished: [], bad: [], others };
    const good = [];
    for (const f of files) {
      if (f.why) made.bad.push({ file: f.name, why: f.why });
      else try { pick(c, {}, f.path); good.push(f); } catch (e) { made.bad.push({ file: f.name, why: e.message.replace(/。没有换$/, '') }); }
    }
    for (const [f, { sure, guess }] of align(c, good)) {
      const node = sure ?? guess;
      const got = pick(c, node ?? {}, f.path);
      const only = node && !c.flow && atSource(c, node).why;
      const item = { file: f.name, ...(node && { id: node.id }), ...(only && { only }), got };
      made[got.finished ? 'finished' : sure ? 'matched' : guess ? 'unsure' : 'none'].push(item);
    }
    return made;
  });
}

// 照 match 换上：[{ file, at }]，at 从案件或流程里取出节点。先全部看过，有一份不行就一份都不换。回要说的话。
export function useBatch(c, sources, match, always) {
  if (!match.length) throw new Error('一份都没有选，没有换');
  return withFiles(c, sources, (files) => {
    const list = match.map(({ file, at }) => {
      const f = files.find((x) => nfc(x.name) === nfc(file));
      if (!f || f.why) throw new Error(`这一批里没有「${file}」，或读不出来。没有换`);
      const node = at(c);
      const got = pick(c, node, f.path);
      if (always && got.finished) throw new Error(`「${file}」像是办过的成品，要以后都用，得先清掉旧案内容，请单独给《${node.title}》换。这一批都没有换`);
      const why = always && !c.flow && atSource(c, node).why;
      return { at, file: f.path, node, why, always: always && !why };
    });
    const twice = list.find((x, i) => list.findIndex((y) => y.node.id === x.node.id) !== i);
    if (twice) throw new Error(`有几份都选给了《${twice.node.title}》，只能用一份。没有换`);
    if (c.flow) changeFlowTemplates(c.id, list.map(({ at, file }) => ({ at, file })));
    else changeTemplates(c.name, list);
    const say = (items) => items.map(({ node }) => `《${node.title}》`).join('');
    const [all, here] = [list.filter((x) => x.always), list.filter((x) => !x.always)];
    return [all.length && `以后都用的换了 ${all.length} 份：${say(all)}`, here.length && `只用在本案的换了 ${here.length} 份：${say(here)}${always ? `（${[...new Set(here.map((x) => x.why))].join('；')}）` : ''}`].filter(Boolean).join('；');
  });
}
