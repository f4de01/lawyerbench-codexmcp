// 自带的图和文书。节点带着「文书键」（doc），改名、挪动以后照样对得上：模板和所需信息在这里取，
// 要用哪些材料（ready.mjs）、哪些是固定内容（fixed.mjs）也按它取，都不看节点的名称。
import { createHash, randomUUID } from 'node:crypto';
import { readFileSync } from 'node:fs';

const read = (name) => JSON.parse(readFileSync(new URL(name, import.meta.url), 'utf8'));
const { documents, facts } = read('./documents.json');
export const FACTS = facts;
export const { version: VERSION } = read('./manifest.json');

// 名称和自带文书完全一样的，就是那份文书。
export const docKey = (title) => (Object.hasOwn(documents, title) ? title : undefined);
// 一个节点对应的自带文书：{ template, facts }，不是自带的回空。
export const docOf = (node) => (docKey(node.doc) ? documents[node.doc] : {});
export const templateUrl = (name) => new URL(`./templates/${encodeURIComponent(name)}`, import.meta.url);

// 节点的身份。自带节点的照文书键算，每次都一样；新加的随机给。
export const newId = () => randomUUID().slice(0, 8);
const fixedId = (key) => createHash('sha256').update(key).digest('hex').slice(0, 8);

const graphs = Object.fromEntries(Object.entries(read('./graphs.json')).map(([name, modules]) => [name,
  modules.map((m) => ({ ...m, nodes: m.nodes.map((n) => ({ ...n, doc: n.title, id: fixedId(n.title) })) }))]));
export const builtinNames = Object.keys(graphs);
export const builtinGraph = (name) => (Object.hasOwn(graphs, name) ? structuredClone(graphs[name]) : null);

// 0.4 的案件和存下的图，节点没有身份：照名称补上，每次补出来都一样，所以不用急着写回去，下次存的时候一起存。
// 多数节点是某张自带图里的，就当来自那张图。
export function identify(data) {
  const old = (data.modules ?? []).flatMap((m) => m.nodes ?? []);
  if (old.every((n) => n.id)) return data;
  const used = new Set(old.map((n) => n.id));
  const fill = (module, n) => {
    if (n.id) return n;
    const kept = data.identity?.[`${module}|${n.title}`];
    if (kept && !used.has(kept.id)) {
      used.add(kept.id);
      return { ...n, ...kept };
    }
    const doc = docKey(n.title);
    const id = doc && !used.has(fixedId(doc)) ? fixedId(doc) : fixedId(`${module}|${n.title}`);
    used.add(id);
    return { ...n, id, ...(doc && { doc }) };
  };
  const modules = data.modules.map((m) => ({ ...m, nodes: (m.nodes ?? []).map((n) => fill(m.title, n)) }));
  const ids = new Set(modules.flatMap((m) => m.nodes.map((n) => n.id)));
  const name = builtinNames.find((x) => graphs[x].flatMap((m) => m.nodes).filter((n) => ids.has(n.id)).length * 2 > ids.size);
  return { ...(name && { source: { kind: '自带', name } }), ...data, modules };
}
