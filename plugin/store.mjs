// 案件、材料和流程图都是本机文件；这里只管读写，不管界面和协议。
import { createHash } from 'node:crypto';
import { closeSync, copyFileSync, existsSync, mkdirSync, openSync, readdirSync, readFileSync, readSync, renameSync, rmSync, rmdirSync, statSync, utimesSync, writeFileSync } from 'node:fs';
import { homedir } from 'node:os';
import { basename, dirname, extname, isAbsolute, join, resolve, sep } from 'node:path';
import { crc32, openZip } from './archive.mjs';
import { docKey, identify, newId } from './builtin.mjs';
import { labels, openDocx, rows, yellowList } from './docx.mjs';
import { fixPath, isCut } from './names.mjs';
import { onlyKnown } from './ready.mjs';
import { trash } from './trash.mjs';

const HOME = process.env.LAWYERBENCH_HOME || homedir();
export const CASES = join(HOME, '律师工作台'); // 新案件默认建在这里
export const ROOT = join(HOME, '.lawyerbench'); // 全部案件共用的，在插件目录之外
const LIST = join(ROOT, '案件列表.json'); // 只记各案件的文件夹路径
const REMOVED = join(ROOT, '移走的案件.json'); // 从列表移走的，同样只记路径；案件文件夹不动
export const OLD_GRAPHS = join(ROOT, '节点图'); // 0.4 存下来重复用的图，文件夹名不跟着改叫法
const SETTINGS = join(ROOT, '设置.json');
const FIRM = join(ROOT, '律所信息.json');
const CASE_FILE = '案件.json';
const OLD_FILE = '案件（换图前）.json';
export const KINDS = ['材料', '模板', '指引'];
export const INBOX = '待分类'; // 导入的文件先放在这里，模型分好类再挪进上面三个
export const DOCS = '文书';
// 案件文件夹里由工作台自己写的东西，不当作可导入的材料。
const SCANS = '.识别'; // 本地识别过的文字
const COPIES = '.写出'; // 每份文书刚写出时的样子，用来看律师改了哪里
const OWN = [INBOX, ...KINDS, DOCS, SCANS, COPIES, CASE_FILE, OLD_FILE, 'AGENTS.md', 'CLAUDE.md'];

export const nfc = (s) => String(s ?? '').normalize('NFC').trim();
export const readJson = (path) => JSON.parse(readFileSync(path, 'utf8').replace(/^\uFEFF/, ''));

const pause = (ms) => Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, ms);

// 先写旁边再换名，中途断掉也不会留下半个文件。Windows 上杀毒或同步软件可能正占着文件，稍等再试。
export function moveInto(tmp, path) {
  try {
    rename(tmp, path);
  } catch (e) {
    rmSync(tmp, { force: true });
    throw e;
  }
}
function rename(from, to) {
  for (let i = 0; ; i++) {
    try {
      return renameSync(from, to);
    } catch (e) {
      if (i >= 5 || !['EPERM', 'EACCES', 'EBUSY'].includes(e.code)) throw e;
      pause(50 * (i + 1));
    }
  }
}
export function writeJson(path, data) {
  mkdirSync(dirname(path), { recursive: true });
  const tmp = `${path}.${process.pid}.tmp`;
  writeFileSync(tmp, JSON.stringify(data, null, 2) + '\n');
  moveInto(tmp, path);
}

// 每个对话、每个子 agent 都有自己的服务进程，所以改文件前要在磁盘上占位，占到后再读。
// 正常只占几毫秒；占了十秒还在，就是上一个进程中途没了。
export function locked(path, work, tries = 600) {
  mkdirSync(dirname(path), { recursive: true });
  const lock = join(dirname(path), `.${basename(path)}.lock`);
  for (let i = 0; ; i++) {
    try {
      closeSync(openSync(lock, 'wx'));
      break;
    } catch (e) {
      // Windows 上别人刚删掉占位时，会短暂报 EPERM
      if (!['EEXIST', 'EPERM', 'EACCES', 'EBUSY'].includes(e.code) || i > tries) throw e;
      try {
        if (Date.now() - statSync(lock).mtimeMs > 10000) rmSync(lock, { force: true });
      } catch { /* 刚好被放开了 */ }
      pause(20);
    }
  }
  try {
    return work();
  } finally {
    rmSync(lock, { force: true });
  }
}

export const unquote = (s) => s.replace(/^(["'])(.*)\1$/, '$2').replace(/^[“‘](.*)[”’]$/, '$1');
// 用户和模型给的路径可能带引号或 ~。服务自己的当前目录没有意义，所以只收完整路径。
export function fullPath(input) {
  const path = unquote(String(input ?? '').trim()).replace(/^~(?=$|[\\/])/, () => homedir());
  if (!isAbsolute(path)) throw new Error(`请给完整路径，不能是「${path}」`);
  return resolve(path);
}

// Windows 不许这些字符和名字，Mac 上也照办，文件夹才能两边拷来拷去。
export function fileName(name) {
  const safe = nfc(name).replace(/[\\/:*?"<>|\u0000-\u001f]/g, '_').replace(/^\.+|[. ]+$/g, '');
  if (!safe) throw new Error(nfc(name) ? `「${nfc(name)}」里没有能做文件名的字` : '名称不能为空');
  return /^(con|prn|aux|nul|com\d|lpt\d)(\.|$)/i.test(safe) ? `_${safe}` : safe;
}

// ---- 设置 ----

// 扫描件怎么读。额度是跟着律师的账号走的，所以全部案件共用一个设置。
export const SCAN_MODES = ['模型看图', '本地优先', '只用本地'];
export function scanMode() {
  const { scans, local_ocr } = existsSync(SETTINGS) ? readJson(SETTINGS) : {};
  return SCAN_MODES.includes(scans) ? scans : SCAN_MODES[local_ocr ? 2 : 0]; // 0.3.0 只记了 local_ocr
}
export function setScanMode(scans) {
  if (!SCAN_MODES.includes(scans)) throw new Error(`扫描件的读法只能是：${SCAN_MODES.join('、')}`);
  writeJson(SETTINGS, { scans });
}
// 律所信息填一次，以后的案件都能用。只有一套；空着的项不留。
const person = (x) => {
  const [name, phone] = [nfc(x?.name), nfc(x?.phone)];
  if (!name && phone) throw new Error(`「${phone}」是谁的电话？写上姓名`);
  return name && { name, ...(phone && { phone }) };
};
export const firmInfo = () => (existsSync(FIRM) ? readJson(FIRM) : {});
export const setFirmInfo = (more) => locked(FIRM, () => saveFirm(more));
// 只填还空着的，回填了哪几项。
export const fillFirmInfo = (given) => locked(FIRM, () => {
  const blank = Object.entries(given).filter(([key]) => !firmInfo()[key]);
  saveFirm(Object.fromEntries(blank));
  return blank.map(([key]) => key);
});
function saveFirm(more) {
  const all = { ...firmInfo(), ...more };
  const people = (list) => (list ?? []).map(person).filter(Boolean);
  const firm = { name: nfc(all.name), address: nfc(all.address), phone: nfc(all.phone), postcode: nfc(all.postcode), lead: person(all.lead), members: people(all.members), contacts: people(all.contacts) };
  writeJson(FIRM, Object.fromEntries(Object.entries(firm).filter(([, v]) => v?.length || v?.name)));
}
// 客户端自己能打开电脑上的文件，工作台拦不全，所以「只用本地」时每次都交代，也不说文件夹在哪。
export const LOCAL_ONLY = '扫描件设的是「只用本地」：律师不让把图片交给模型。只用工作台给的文字，不要用看图、截图、命令行等别的办法打开案件里的图片和扫描件；看不清的请律师对照原件。';
export const where = (c, file = '') => (scanMode() === '只用本地' ? file : join(c.folder, ...file.split('/')));
// 用本地识别时要的：结果存在哪，这一次认到几点为止（客户端等一个工具通常不超过一分钟），认不清的页能不能交给模型看图。
export function ocrFor(c) {
  const mode = scanMode();
  return mode === '模型看图' ? null : { dir: join(c.folder, SCANS), until: Date.now() + 25000, fallback: mode === '本地优先' };
}
// 核对原文、搜索时用本机识别的字，不花额度，三种读法都一样；准不准把图给模型仍照设置。
export const localText = (c) => ({ dir: join(c.folder, SCANS), until: Date.now() + 25000, fallback: scanMode() !== '只用本地' });
// 本地优先时，有哪几页把图片交给过模型。
export function sentPages(c) {
  const dir = join(c.folder, SCANS);
  if (!existsSync(dir)) return [];
  return [...new Set(readdirSync(dir).filter((f) => f.endsWith('.seen')).map((f) => readFileSync(join(dir, f), 'utf8').replace(/^(.*?)(?= 第\d+页$|$)/, fixPath)))].sort();
}

// 导入后试读的结果，见 intake.mjs。几个对话可能同时在读，所以并进去，不整份覆盖。
const probePath = (folder) => join(folder, SCANS, '试读.json');
export const probesOf = (folder) => (existsSync(probePath(folder)) ? readJson(probePath(folder)) : {});
export const keepProbes = (folder, more) => locked(probePath(folder), () => writeJson(probePath(folder), { ...probesOf(folder), ...more }));

// ---- 案件 ----

const pathsIn = (file) => (existsSync(file) ? readJson(file) : []);
const folders = () => pathsIn(LIST);
const removed = () => pathsIn(REMOVED).filter((folder) => !folders().includes(folder));

// 案件文件夹，和各案件导入过的文件夹。移走的也算，「只用本地」照样管着里面的图。
export const caseFolders = () => [...folders(), ...removed()].flatMap((folder) => {
  try {
    return [folder, ...(readJson(join(folder, CASE_FILE)).sources ?? [])];
  } catch {
    return [folder];
  }
});

// 0.3 的案件事实长表：只留律师定过的，其余的写文书时重新回原件找。
const fromFacts = (facts) => facts.filter((f) => f.source?.startsWith('律师')).map(({ name, value, source, was = [] }) => (
  { name, value, on: /\d{4}-\d\d-\d\d/.exec(source)?.[0] ?? '', was: was.map((o) => o.value ?? o) }));

// 一个案件读不出来，不影响其他案件。
export function loadCases(list = folders()) {
  const cases = [];
  const broken = [];
  for (const folder of list) {
    try {
      const { name, modules, facts = [], notes = [], sources = [], decided = fromFacts(facts), ...rest } = identify(readJson(join(folder, CASE_FILE)));
      cases.push({ ...rest, name: nfc(name), folder, decided, notes, sources, modules: checkModules(modules, folder) });
    } catch (e) {
      broken.push({ folder, error: e.code === 'ENOENT' ? '找不到了，可能被移走或删除' : `${CASE_FILE} 读不出来：${e.message}` });
    }
  }
  return { cases, broken };
}

// 连同移走的：还能找回，改了它们要用的东西，也要顾到。
export const everyCase = () => loadCases([...folders(), ...removed().filter((folder) => existsSync(join(folder, CASE_FILE)))]);

// 移走的案件。文件夹已经不在的（多半是律师自己删了）不列。
export const removedCases = () => removed().flatMap((folder) => {
  try {
    return [{ name: nfc(readJson(join(folder, CASE_FILE)).name), folder }];
  } catch (e) {
    return e.code === 'ENOENT' ? [] : [{ name: nfc(basename(folder)), folder }];
  }
});

export function findCase(name) {
  const { cases } = loadCases();
  const want = nfc(name);
  const part = (c) => want && c.name.includes(want);
  let found = cases.filter((c) => c.name === want);
  const gone = found.length ? [] : removedCases().filter(part);
  // 说的正是移走的那个，就不去猜名字相近的，免得办到别的案件上。
  if (!found.length && !gone.some((c) => c.name === want)) found = cases.filter(part);
  if (found.length === 1) return found[0];
  if (!found.length && gone.length) throw new Error(`${gone.map((c) => `「${c.name}」`).join('')}已从列表移走，文件都在。先问律师要不要找回`);
  throw new Error(cases.length ? `请指明案件：${cases.map((c) => c.name).join('、')}` : '还没有案件，先新建一个。');
}

// 节点的状态和标黄是照 Word 现算的，不存。
// 0.4 的旧对话还开着时，会把它不认识的节点字段丢掉，案件这一层的留着。所以身份和模板在这一层再记一份，丢了照它补，见 identify。
const saveCase = ({ folder, modules, ...rest }) => {
  const identity = Object.fromEntries(modules.flatMap((m) => m.nodes.map((n) => [`${m.title}|${n.title}`, { id: n.id, doc: n.doc, ...tplOf(n) }])));
  writeJson(join(folder, CASE_FILE), { version: 1, ...rest, identity, modules: modules.map((m) => ({ ...m, nodes: m.nodes.map(({ state, yellow, ...n }) => n) })) });
  guide(folder, rest.name);
};

// 在这个文件夹里新开的对话，靠它知道这是哪个案件、先读什么。Codex 读 AGENTS.md，Claude 读 CLAUDE.md。律师改过的不动；还是旧版本写的就换成新的。
const OLD_GUIDES = ['32bc7a984cba', 'ca6b3f751a2a']; // 0.3.1、0.3.3 写的，去掉案件名后的哈希
function guide(folder, name) {
  const texts = {
    'AGENTS.md': `这个文件夹是律师工作台里的案件「${name}」。进度、每份文书的依据和律师交代过的要求都存在案件里，不靠对话记忆。

- 办这个案件的事之前，先调 case_overview（case 写「${name}」）读总览，就能接着做。
- 律师提出以后都要照办的要求，用 case_overview 的 note 记下；律师定下某项信息以哪个为准，用 decide 记下。
- 律师问某个值从哪来，用 read_file 读那份文书，末尾列着依据。
- 律师只说「接着办」「继续」的，先汇报进度、标黄项和等律师定的事，再问要不要写下一份，等答复再写。
- 律师说「下一步」或要改某份文书时，派一个不带对话历史的子 agent 去写；派不了就在当前对话里写。
- 案件.json 和 文书/ 只用律师工作台的工具写；材料、指引用 read_file 读，不直接打开图片和扫描件。
`,
    'CLAUDE.md': '@AGENTS.md\n',
  };
  for (const [file, text] of Object.entries(texts)) {
    const path = join(folder, file);
    if (!existsSync(path) || OLD_GUIDES.includes(createHash('sha256').update(readFileSync(path, 'utf8').replaceAll(name, '')).digest('hex').slice(0, 12))) writeFileSync(path, text);
  }
}

let moves = []; // 这一次改了哪些文件名，见 follow
export const updateCase = (name, change, tries) => updateIn(findCase(name).folder, change, tries);
export function updateIn(folder, change, tries) {
  return locked(join(folder, CASE_FILE), () => {
    const { cases: [c], broken: [bad] } = loadCases([folder]);
    if (!c) throw new Error(`${folder}：${bad.error}`);
    moves = [];
    try {
      const result = change(c);
      saveCase(c);
      return result;
    } catch (e) {
      for (const [from, to] of moves.reverse()) { // 没存成的，文件名也退回去
        mkdirSync(dirname(from), { recursive: true });
        renameSync(to, from);
      }
      throw e;
    }
  }, tries);
}

// 换图会丢掉进度时，先把原来的留一份在旁边。
export const keepOld = (c) => copyFileSync(join(c.folder, CASE_FILE), join(c.folder, OLD_FILE));

export const createCase = (name, folderInput) => locked(LIST, () => {
  const title = nfc(name);
  if (!title) throw new Error('案件名称不能为空');
  const folder = folderInput ? fullPath(folderInput) : join(CASES, fileName(title));
  const known = folders();
  const file = join(folder, CASE_FILE);
  const opened = existsSync(file);
  if (opened && !folderInput && removed().includes(folder)) throw new Error(`「${title}」以前移走过，文件都在。要接着办就找回来（首页点齿轮）；要另建一个，请换个名称`);
  if (opened && known.includes(folder)) throw new Error(`这个文件夹已经是案件「${readJson(file).name}」：${folder}`);
  const c = opened ? { ...readJson(file), folder } : { name: title, folder, modules: [], sources: [] };
  if (loadCases().cases.some((x) => x.name === nfc(c.name))) throw new Error(`已有叫「${c.name}」的案件`);
  if (opened) checkModules(c.modules, folder);
  for (const kind of KINDS) mkdirSync(join(folder, kind), { recursive: true });
  if (!opened) saveCase(c);
  guide(folder, c.name);
  relist(folder, LIST, REMOVED);
  return { case: c, opened };
});

// 从一张单子挪到另一张。先记上再划掉，中途断了也不会两边都没有。
function relist(folder, to, from) {
  writeJson(to, [...pathsIn(to).filter((x) => x !== folder), folder]);
  if (pathsIn(from).includes(folder)) writeJson(from, pathsIn(from).filter((x) => x !== folder));
}

// 只认写全的名称，免得移走名字相近的。打不开的案件没有名称，照文件夹认。
export const removeCase = (name, folder) => locked(LIST, () => {
  const { cases, broken } = loadCases();
  const hit = folder ? [...cases, ...broken].find((c) => c.folder === folder) : cases.find((c) => c.name === nfc(name));
  if (!hit) throw new Error(`列表里没有叫「${nfc(name)}」的案件，名称要写全`);
  relist(hit.folder, REMOVED, LIST);
});
export const restoreCase = (name) => locked(LIST, () => {
  const want = nfc(name);
  const hit = removedCases().find((c) => c.name === want);
  if (!hit) throw new Error(`移走的案件里没有叫「${want}」的，名称要写全`);
  if (loadCases().cases.some((c) => c.name === want)) throw new Error(`列表里已有叫「${want}」的案件，没有找回`);
  relist(hit.folder, LIST, REMOVED);
});

// 完全删除会动哪些：只有工作台自己的那几样。律师另外放在案件文件夹里的不算，列出来、留着不动。
const LITTER = /^(\.DS_Store|Thumbs\.db|desktop\.ini|\..+\.lock)$/i; // 系统和占位留下的，不用告诉律师
function doomedIn({ name, folder }) {
  const all = readdirSync(folder).filter((x) => !LITTER.test(x));
  const [items, rest] = [all.filter((x) => OWN.includes(nfc(x))), all.filter((x) => !OWN.includes(nfc(x)))];
  const other = [...folders(), ...removed()].find((x) => x !== folder && items.some((i) => inside(x, join(folder, i))));
  if (other) throw new Error(`里面还有另一个案件的文件夹，不能这样删：${basename(other)}`);
  const files = items.flatMap((i) => (statSync(join(folder, i)).isDirectory() ? walk(join(folder, i)).map((f) => `${i}/${f.name}`) : [i]));
  const code = createHash('sha256').update(JSON.stringify([folder, files, rest])).digest('hex').slice(0, 12);
  const count = [INBOX, ...KINDS, DOCS].map((kind) => [kind, files.filter((f) => nfc(f).startsWith(`${kind}/`)).length]).filter(([, n]) => n);
  return { name, folder, items, rest, count: Object.fromEntries(count), code };
}

const DELETED = '（已删除的案件）';
// 在办的、移走的都能删。不带 code 只说会删什么；带上刚才给的 code 才删，中间有了变化就不删。
export function deleteCase(name, code) {
  const want = nfc(name);
  const found = [...loadCases().cases, ...removedCases()].filter((c) => c.name === want);
  if (found.length !== 1) throw new Error(found.length ? `有几个案件都叫「${want}」，请自己到文件夹里删` : `没有叫「${want}」的案件，名称要写全`);
  const [{ folder }] = found;
  const doomed = doomedIn(found[0]);
  if (!code) return doomed;
  locked(join(folder, CASE_FILE), () => {
    const now = doomedIn(found[0]);
    if (now.code !== code) throw new Error('案件里的文件刚有变化，没有删。请再看一遍要删的内容');
    // 先收进一个文件夹再放进回收站：回收站里只有一项，好认也好还原；有文件正开着就挪不动，照原样放回去。
    const pile = join(folder, fileName(want) + DELETED);
    const moved = [];
    try {
      mkdirSync(pile);
      for (const item of now.items) {
        rename(join(folder, item), join(pile, item));
        moved.push(item);
      }
      trash(pile);
    } catch (e) {
      for (const item of moved) rename(join(pile, item), join(folder, item));
      if (existsSync(pile)) rmdirSync(pile);
      throw new Error(`没有删，案件照旧：${['EPERM', 'EACCES', 'EBUSY'].includes(e.code) ? '有文件正开着，关掉 Word 等程序再试' : `${e.message}。可以只从列表移走，再自己删掉文件夹`}`);
    }
  });
  locked(LIST, () => {
    for (const file of [LIST, REMOVED]) if (pathsIn(file).includes(folder)) writeJson(file, pathsIn(file).filter((x) => x !== folder));
  });
  try { // 空了就把文件夹也去掉；还有律师的东西，或正被别的程序占着，就留着
    if (!doomed.rest.length) {
      for (const x of readdirSync(folder)) if (LITTER.test(x)) rmSync(join(folder, x), { force: true });
      rmdirSync(folder);
      // 从回收站还原过的，外面还套着原来那层；也空了就一起去掉
      if (basename(folder).endsWith(DELETED) && basename(dirname(folder)) === fileName(want)) rmdirSync(dirname(folder));
    }
  } catch { /* 留下一个空文件夹，不碍事 */ }
  return doomed;
}

// ---- 导入 ----

const JUNK = /^(\.|~\$|thumbs\.db$|desktop\.ini$|__MACOSX$)/i;

// 列出文件夹里的全部文件，路径一律用 / 分隔。快捷链接不跟，免得绕出去。
function walk(root, skip = []) {
  const out = [];
  const visit = (dir, prefix) => {
    for (const e of readdirSync(dir, { withFileTypes: true })) {
      const path = join(dir, e.name);
      if (JUNK.test(e.name) || skip.includes(path)) continue;
      if (e.isDirectory()) visit(path, `${prefix}${e.name}/`);
      else if (e.isFile()) out.push({ name: prefix + e.name, path });
    }
  };
  visit(root, '');
  return out.sort((a, b) => a.name.localeCompare(b.name, 'zh-CN', { numeric: true }));
}

export const caseFiles = (c, kind) => {
  const dir = join(c.folder, kind);
  return existsSync(dir) ? walk(dir) : [];
};
export const countFiles = (c) => Object.fromEntries([...KINDS, INBOX].map((kind) => [kind, caseFiles(c, kind).length]).filter(([kind, n]) => n || kind !== INBOX));

const stamp = () => new Date(Date.now() - new Date().getTimezoneOffset() * 60000).toISOString();
export const today = () => stamp().slice(0, 10);
// 要被换掉的那一版，收进「旧版」。
function shelve(c, m, node, path) {
  const old = join(c.folder, DOCS, '旧版', fileName(m.title), `${fileName(node.title)}（${stamp().slice(0, 19).replace('T', ' ').replaceAll(':', '')}）${extname(path)}`);
  mkdirSync(dirname(old), { recursive: true });
  copyFileSync(path, old);
  return old;
}
// 换上新写的一版。没换成的，刚收的那份旧版也撤掉。
export function replaceDoc(c, m, node, path, body) {
  const had = existsSync(path);
  if (had && !(statSync(path).mode & 0o200)) throw new Error(`《${node.title}》的文件是只读的，没有写。请律师在文件夹里右键这个文件，点「属性」，去掉「只读」，再来一次：${path}`);
  mkdirSync(dirname(path), { recursive: true });
  const old = had && !readFileSync(path).equals(body) && shelve(c, m, node, path);
  try {
    const tmp = join(dirname(path), `.${process.pid}.tmp`);
    writeFileSync(tmp, body);
    moveInto(tmp, path);
  } catch (e) {
    if (old) rmSync(old, { force: true });
    throw e;
  }
}

export const inside = (path, dir) => path === dir || path.startsWith(dir.endsWith(sep) ? dir : dir + sep);

// 压缩包里的文件，名字照能存进 Windows 的改。
const zipped = (path) => openZip(path).filter((e) => !e.name.split('/').some((part) => JUNK.test(part)))
  .map((e) => ({ ...e, name: e.name.split('/').map((part) => fileName(part.replace(/^[. ]+$/, '_'))).join('/') }));

// 来源可以是一个文件夹，也可以是几个文件、压缩包。乱码的名字改回正常的；正常的那个名字已经有了，就不去占。
export function listSources(c, inputs) {
  const paths = [...new Set(inputs.map(fullPath))];
  const entries = paths.flatMap((source) => {
    if (!existsSync(source)) throw new Error(`找不到：${source}`);
    if (inside(resolve(HOME), source)) throw new Error(`范围太大，请给具体的文件夹：${source}`);
    if ([INBOX, ...KINDS].some((kind) => inside(source, join(c.folder, kind)))) throw new Error('这些文件已经在案件里了');
    if (!statSync(source).isDirectory()) {
      if (/\.zip$/i.test(source)) return zipped(source);
      if (/\.(rar|7z|tar|gz|tgz)$/i.test(source)) throw new Error(`只能直接收 .zip，这个请先解压：${source}`);
      return [{ name: basename(source), path: source }];
    }
    // 案件文件夹本身也可以是来源（文件原本就放在里面），这时略过工作台自己的。
    return walk(source, source === c.folder ? OWN.map((name) => join(source, name)) : [c.folder]);
  });
  const taken = new Set(entries.map((e) => nfc(e.name)));
  for (const e of entries) {
    const good = fixPath(e.name);
    if (good === e.name || taken.has(nfc(good))) continue;
    e.cut = isCut(e.name);
    e.fixed = true;
    e.name = good;
    taken.add(nfc(good));
  }
  const names = entries.map((e) => nfc(e.name));
  const twice = names.find((n, i) => names.indexOf(n) !== i);
  if (twice) throw new Error(`几个来源里都有「${twice}」，请分开给`);
  return entries;
}

// 分出新文件、案件里已有的、和案件里同名但内容不同的。
// 按文件名和内容认，所以在三类之间挪过、或换个来源再给一次，都不会重复导入。
function survey(c, entries) {
  const byName = new Map();
  const byPath = new Set();
  const all = [];
  for (const kind of [INBOX, ...KINDS]) {
    for (const f of caseFiles(c, kind)) {
      const key = nfc(basename(f.path));
      byName.set(key, [...(byName.get(key) ?? []), f.path]);
      byPath.add(nfc(f.name));
      all.push(f);
    }
  }
  const result = { fresh: [], same: [], changed: [] };
  for (const e of entries) {
    const had = byName.get(nfc(basename(e.name))) ?? [];
    if (had.some((path) => sameAs(e, path)) || (e.cut && all.some((f) => completed(e.name, f.name) && sameAs(e, f.path)))) result.same.push(e);
    else result[byPath.has(nfc(e.name)) ? 'changed' : 'fresh'].push(e);
  }
  return result;
}

// 只记文件夹；已被包在别的来源里的不重复记。
function rememberSources(c, inputs) {
  const dirs = inputs.map(fullPath).filter((p) => p !== c.folder && statSync(p).isDirectory());
  if (dirs.every((d) => c.sources.some((s) => inside(d, s)))) return;
  updateCase(c.name, (now) => {
    for (const d of dirs) {
      if (!now.sources.some((s) => inside(d, s))) now.sources = [...now.sources.filter((s) => !inside(s, d)), d];
    }
  });
}

// 压缩包里的，照包里记的大小和校验码比，不用解开。
const sameAs = (e, path) => (e.path ? sameContent(e.path, path) : statSync(path).size === e.size && crc32(readFileSync(path)) === e.crc);

function sameContent(a, b) {
  const [s, t] = [statSync(a), statSync(b)];
  if (s.size !== t.size) return false;
  if (Math.abs(s.mtimeMs - t.mtimeMs) < 1) return true; // 复制时带上了修改时间，不必每次重读
  const fds = [];
  try {
    for (const path of [a, b]) fds.push(openSync(path, 'r'));
    const [x, y] = [Buffer.alloc(1 << 20), Buffer.alloc(1 << 20)];
    for (;;) {
      const n = readSync(fds[0], x, 0, x.length, null);
      const m = readSync(fds[1], y, 0, y.length, null);
      if (n !== m || !x.subarray(0, n).equals(y.subarray(0, m))) return false;
      if (!n) return true;
    }
  } finally {
    fds.forEach((fd) => closeSync(fd));
  }
}

// ---- 改名 ----

// 给案件里的文件换名字，每份文书的依据里记的出处跟着换。to 回新名字（不带材料、模板那一层）。占着的、挪不动的留在原处。
function renameFiles(c, to) {
  const wanted = (now) => [INBOX, ...KINDS].flatMap((kind) => caseFiles(now, kind).flatMap((f) => {
    const name = to(f);
    return name === f.name ? [] : [{ kind, ...f, to: name }];
  }));
  const done = { moved: [], stuck: [], cut: [] };
  if (!wanted(c).length) return done;
  return updateCase(c.name, (now) => {
    for (const f of wanted(now)) {
      const target = join(c.folder, f.kind, ...f.to.split('/'));
      try {
        if (existsSync(target)) throw new Error('同名的已经有了');
        mkdirSync(dirname(target), { recursive: true });
        rename(f.path, target);
        if (isCut(f.name)) done.cut.push(f.to);
        done.moved.push([nfc(`${f.kind}/${f.name}`), nfc(`${f.kind}/${f.to}`)]);
      } catch (e) {
        done.stuck.push(`${f.kind}/${f.to}（${e.code ?? e.message}）`);
        continue;
      }
      tidy(dirname(f.path), c.folder);
    }
    retrack(now, done.moved);
    return done;
  });
}
// 图上的，和删掉以后放进「已移除」的。c.removed 每项是 { module 原来的阶段, at 原来第几个, node }。
export const everyNode = (c) => [...c.modules.flatMap((m) => m.nodes), ...(c.removed ?? []).map((x) => x.node)];
export const pastNodes = (c) => (c.undo ?? []).flatMap((u) => u.modules.flatMap((m) => m.nodes)); // 撤销时要还回去的
// 文件换了名字，记着它的地方跟着换。moved 是 [原名, 新名]。
function retrack(c, moved) {
  moved.sort(([a], [b]) => b.length - a.length);
  const source = (e) => {
    for (const [from, name] of moved) if (e.source?.includes(from)) return { ...e, source: e.source.replace(from, () => name) };
    return e;
  };
  const renamed = new Map(moved);
  const track = (path) => renamed.get(path) ?? path;
  for (const n of [...everyNode(c), ...pastNodes(c)]) {
    for (const key of ['from', 'tpl']) if (n[key]) n[key] = track(n[key]);
    if (n.wrote) n.wrote.name = track(n.wrote.name);
    if (n.tplKept) n.tplKept = { ...n.tplKept, tpl: track(n.tplKept.tpl) };
    if (n.tplOld?.tpl) n.tplOld = { tpl: track(n.tplOld.tpl) };
    for (const key of ['refused', 'tplPassed']) n[key] &&= n[key].map(track);
    n.maybe &&= n.maybe.map((x) => ({ ...x, path: track(x.path) }));
    n.used &&= n.used.map((e) => ({ ...source(e), ...(e.others && { others: e.others.map(source) }), ...(e.was && { was: e.was.map(source) }) }));
  }
}
// 空了的子文件夹不留。
function tidy(dir, top) {
  try {
    for (; dir !== top; dir = dirname(dir)) rmdirSync(dir);
  } catch { /* 还有别的文件 */ }
}
// 以前导入的乱码名改回来。
export const repairNames = (c) => renameFiles(c, (f) => fixPath(f.name));
export const garbled = (c) => [INBOX, ...KINDS].flatMap((kind) => caseFiles(c, kind)).filter((f) => fixPath(f.name) !== f.name).length;
// broken 是不是 whole 缺了字的样子：缺的那个汉字是 _，后面的符号可能也是。
function fits(broken, whole) {
  const [a, b] = [[...broken], [...whole]];
  const at = a.findIndex((ch, i) => ch !== b[i]);
  return at >= 0 && a.length === b.length && b[at] > '\x7f' && a.every((ch, i) => ch === '_' || ch === b[i]);
}
// 缺字的路径照完整的那条补全，补不了回空。外面的文件夹可能差几层，所以从里往外对；和文件名并在一起的文件夹（斜杠也被吞了）照样分开。
function completed(broken, whole) {
  const parts = whole.split('/');
  const tails = parts.map((_, i) => parts.slice(i).join('/'));
  for (const part of [broken, basename(broken)]) {
    const tail = tails.find((x) => fits(part, x));
    if (tail) return broken.slice(0, broken.length - part.length) + tail;
  }
  return '';
}
// 解压时缺了字、留着 _ 的，这次来源里有内容一样、名字完整的，就照它补全。回对上了的那几个。
function completeNames(c, fresh) {
  const found = new Map();
  for (const f of [INBOX, ...KINDS].flatMap((kind) => caseFiles(c, kind)).filter((x) => x.name.includes('_'))) {
    const e = fresh.find((x) => ![...found.values()].includes(x) && completed(f.name, x.name) && sameAs(x, f.path));
    if (e) found.set(f.path, e);
  }
  if (found.size) renameFiles(c, (f) => (found.has(f.path) ? completed(f.name, found.get(f.path).name) : f.name));
  return [...found.values()];
}

// 把新文件复制进「待分类」，保留文件名和来源里的子文件夹。没给来源就看以前导入过的文件夹，和案件文件夹里散放的文件。
// 客户端等一个工具通常不超过一分钟，所以到点先停，left 是还没复制的；再来一次会接着复制。
export function importFiles(c, inputs, until = Date.now() + 25000) {
  const done = { added: 0, same: 0, changed: [], failed: [], cut: [], fixed: false, left: 0 };
  for (const group of inputs.length ? [inputs] : [...c.sources, c.folder].map((source) => [source])) {
    let found;
    try {
      found = survey(c, listSources(c, group));
    } catch (e) {
      if (inputs.length) throw e;
      done.failed.push(e.message);
      continue;
    }
    const filled = completeNames(c, found.fresh);
    found.fresh = found.fresh.filter((e) => !filled.includes(e));
    done.same += filled.length;
    rememberSources(c, inputs); // 先记下，中途断了也能用「检查新文件」接上
    done.same += found.same.length;
    done.changed.push(...found.changed.map((e) => e.name));
    for (const e of found.fresh) {
      const { name, path } = e;
      if (done.added && Date.now() > until) {
        done.left++;
        continue;
      }
      const target = join(c.folder, INBOX, ...name.split('/'));
      try {
        mkdirSync(dirname(target), { recursive: true });
        const tmp = join(dirname(target), `.${process.pid}.tmp`);
        if (path) copyFileSync(path, tmp);
        else e.write(tmp);
        if (path) try {
          const { atime, mtime } = statSync(path);
          utimesSync(tmp, atime, mtime);
        } catch { /* 只读文件在 Windows 上改不了时间，不碍事 */ }
        moveInto(tmp, target);
        done.added++;
        if (e.cut) done.cut.push(name);
        done.fixed ||= !!(path && e.fixed);
      } catch (e) {
        done.failed.push(`${name}（${e.code ?? e.message}）`);
      }
    }
  }
  return done;
}

// 把「待分类」里的挪进三类。挪不动、或那边已有不同的同名文件，就留在原处。
export function sortFiles(c, sorted) {
  const plain = (s) => nfc(sep === '\\' ? String(s).replaceAll('\\', '/') : s).replace(/^\.\/|\/+$/g, '').replace(new RegExp(`^${INBOX}(/|$)`), '');
  const waiting = caseFiles(c, INBOX);
  const done = { moved: Object.fromEntries(KINDS.map((k) => [k, 0])), clash: [], failed: [], missing: [] };
  const rules = sorted.map((r) => {
    if (!KINDS.includes(r.kind)) throw new Error(`分类只能是：${KINDS.join('、')}`);
    const path = plain(r.path);
    const all = path === '' || path === '.';
    const good = nfc(fixPath(path)); // 模型手里可能还是改名前的乱码
    const covers = (name) => all || [path, good].some((x) => name === x || name.startsWith(`${x}/`));
    if (!waiting.some((f) => covers(nfc(f.name)))) done.missing.push(r.path);
    return { kind: r.kind, covers, depth: all ? 0 : path.length };
  }).sort((a, b) => b.depth - a.depth); // 写得更具体的优先
  for (const { name, path } of waiting) {
    const rule = rules.find((r) => r.covers(nfc(name)));
    if (!rule) continue;
    const target = join(c.folder, rule.kind, ...name.split('/'));
    try {
      if (existsSync(target)) {
        if (!sameContent(path, target)) {
          done.clash.push(`${rule.kind}/${name}`);
          continue;
        }
        rmSync(path); // 那边已有一模一样的
      } else {
        mkdirSync(dirname(target), { recursive: true });
        rename(path, target);
      }
      done.moved[rule.kind]++;
      tidy(dirname(path), c.folder);
    } catch (e) {
      if (existsSync(path)) done.failed.push(`${name}（${e.code ?? e.message}）`);
    }
  }
  return done;
}

// ---- 流程图 ----

// 状态照 Word 现算：没有文件是 todo，还有黄色是 draft，没有黄色是 done。律师在 Word 里改完存盘，进度就跟着变。
const seen = new Map();
function progressOf(folder, file) {
  const path = join(folder, ...file.split('/'));
  try {
    const { mtimeMs, size } = statSync(path);
    if (!/\.docx$/.test(file)) return { state: 'done', yellow: [] };
    let hit = seen.get(path);
    if (hit?.mtimeMs !== mtimeMs || hit.size !== size) {
      const doc = openDocx(readFileSync(path));
      hit = { mtimeMs, size, yellow: yellowList(doc), rows: rows(doc), labels: labels(doc) };
      seen.set(path, hit);
    }
    return { state: hit.yellow.length ? 'draft' : 'done', yellow: hit.yellow };
  } catch (e) {
    if (e.code === 'ENOENT') return { state: 'todo', yellow: [] };
    return { state: 'draft', yellow: [{ text: '', near: `这份 Word 读不出来：${e.message}` }] };
  }
}
export const rowsOf = (folder, file) => seen.get(join(folder, ...file.split('/')))?.rows ?? []; // 载入案件时已经读过
export const labelsOf = (folder, file) => seen.get(join(folder, ...file.split('/')))?.labels ?? [];

const copies = new Map();
const copyPath = (folder, file) => join(folder, COPIES, ...file.split('/').slice(1).join('/').replace(/\.docx$/, '.json').split('/'));
export function writtenOf(folder, file) {
  const path = copyPath(folder, file);
  if (!existsSync(path)) return null;
  const { mtimeMs, size } = statSync(path);
  if (copies.get(path)?.stamp !== `${mtimeMs}|${size}`) copies.set(path, { stamp: `${mtimeMs}|${size}`, lines: readJson(path) });
  return copies.get(path).lines;
}
export function keepWritten(folder, file, lines) {
  writeJson(copyPath(folder, file), lines);
  copies.delete(copyPath(folder, file));
}

// ---- 文书的文件名 ----

const pathOf = (c, file) => join(c.folder, ...file.split('/'));
// Word 开着时旁边有个 ~$ 开头的文件，名字长的会去掉开头一两个字。
export const wordLock = (path) => [0, 1, 2].map((n) => join(dirname(path), `~$${basename(path).slice(n)}`)).find((x) => existsSync(x));
// 这份文书该叫什么。名字被另一份占着的（「已移除」的也算），后面加（2）。taken 另给时，连它也避开。
export function fileFor(c, m, node, ext, taken = () => false) {
  const base = `${DOCS}/${fileName(m.title)}/${fileName(node.title)}`;
  const owned = new Set(everyNode(c).filter((n) => n !== node && n.file).map((n) => n.file.toLowerCase()));
  for (let i = 1; ; i++) {
    const file = `${base}${i > 1 ? `（${i}）` : ''}${ext}`;
    if (!owned.has(file.toLowerCase()) && !taken(file)) return file;
  }
}
// 文件名和图上对不上的：改过名，当时 Word 正开着。free 是现在能改的。
export const misnamed = (c) => c.modules.flatMap((m) => m.nodes.flatMap((n) => {
  if (!docFile(n.file) || !existsSync(pathOf(c, n.file))) return [];
  const same = (file) => file?.toLowerCase() === n.file.toLowerCase(); // 只改大小写的，Windows 上看着像已经有了
  const to = fileFor(c, m, n, extname(n.file), (file) => !same(file) && existsSync(pathOf(c, file)));
  // 以前的版本里，两份可能写进了同一个文件，不知道归谁，不动
  if (everyNode(c).some((y) => y !== n && same(y.file))) return [];
  return to === n.file ? [] : [{ n, to, free: !wordLock(pathOf(c, n.file)) }];
}));
// 写好的 Word 跟着节点改名、换文件夹，内容不动；刚写出时留的那份和别处记的出处一起跟着。占着的先不改，回还没跟上的。
export function follow(c) {
  const stuck = new Set();
  // 一份让出名字以后，另一份可能才改得了，所以改一份看一遍
  for (let next; (next = misnamed(c).find((x) => x.free && !stuck.has(x.n)));) {
    const { n, to } = next;
    const from = n.file;
    const pairs = [[pathOf(c, from), pathOf(c, to)], [copyPath(c.folder, from), copyPath(c.folder, to)]].filter(([old]) => existsSync(old));
    const done = [];
    try {
      for (const [old, now] of pairs) {
        mkdirSync(dirname(now), { recursive: true });
        renameSync(old, now);
        done.push([old, now]);
      }
    } catch {
      done.reverse().forEach(([old, now]) => renameSync(now, old));
      stuck.add(n);
      continue;
    }
    moves.push(...done);
    for (const [old] of done) tidy(dirname(old), c.folder);
    n.file = to;
    retrack(c, [[from, to]]);
  }
  return misnamed(c).map((x) => x.n);
}

// Word 由工作台写，或律师办好了导入的；PDF、照片和旧的 .doc 只会是导入的成品。
export const docFile = (file) => (/^文书\/[^\\]+\.(docx|doc|wps|pdf|jpe?g|png)$/.test(file ?? '') && !file.split('/').includes('..') ? file : null);

const writing = ({ file, from, hash, on, used, wrote, filled }) => ({ file, from, hash, on, used, wrote, filled });
// 节点上和模板有关的几样，存、撤销、带进流程都一起走
const TPL = ['tpl', 'tplPassed', 'tplOld', 'tplBase', 'tplKept'];
export const tplOf = (n) => Object.fromEntries(TPL.filter((key) => n?.[key] && n[key].length !== 0).map((key) => [key, n[key]]));
// 不靠文书的进度：elsewhere 是律师说在别处办好了，maybe 是认出来等律师确认的，refused 是律师说不是的。
const claiming = ({ elsewhere, maybe, refused }) => ({ ...(elsewhere === true && { elsewhere }), ...(maybe?.length && { maybe }), ...(refused?.length && { refused }) });
const stateOf = (folder, n) => (n.elsewhere === true ? { state: 'done', yellow: [] } : docFile(n.file) ? progressOf(folder, n.file) : { state: 'todo', yellow: [] });
export const stateNow = (c, n) => ({ ...n, ...stateOf(c.folder, n) }); // 「已移除」的，载入案件时不算，用到再算
// 没有身份的是新加的：名称和自带文书一样，就接上它的文书键。
const identity = (n) => {
  const doc = n?.id ? n.doc : docKey(nfc(n?.title));
  return { id: n?.id ?? newId(), ...(doc && { doc }) };
};
// 图只留阶段、节点的身份和文书键、顺序、三种标记和期限原文；文书和进度只跟着案件走，这时才给 folder。
// kinds 是律师自己加的节点要哪几种材料，见 ready.mjs。tpl 是这个节点指定用的空白模板（案件「模板」里的），tplPassed 是名称碰巧一样、不用的，tplOld 是换掉的上一份（空的是原来没用本案的），tplBase 是换成自己的时自带那份的样子，tplKept 是流程里去掉时替案件留的那份（见 saving.mjs），from 是成品从哪份材料来的，used 是这份文书的依据，hash 是写出时的 Word，on 是写出的时间，wrote 是写的时候这个节点用的模板，filled 是用新模板重写以前律师在旧那份里补的、改的字。
export function checkModules(input, folder) {
  if (!Array.isArray(input)) throw new Error('modules 要是一个列表');
  const unique = (titles, where) => {
    titles.forEach((t, i) => {
      if (!t) throw new Error(`${where}有空的名称`);
      if (titles.indexOf(t) !== i) throw new Error(`${where}重复：${t}`);
    });
  };
  const modules = input.map((m) => ({
    title: nfc(m?.title),
    nodes: (m?.nodes ?? []).map((n) => ({
      ...identity(n),
      title: nfc(n?.title),
      ...(n?.conditional === true && { conditional: true }),
      ...(nfc(n?.choice) && { choice: nfc(n.choice) }),
      ...(folder && n?.skip === true && { skip: true }),
      ...(nfc(n?.deadline) && { deadline: nfc(n.deadline) }),
      ...(folder && docFile(n?.file) && writing(n)),
      ...(folder && tplOf(n)),
      ...(onlyKnown(n?.kinds).length && { kinds: onlyKnown(n.kinds) }),
      ...(folder && n?.also && { also: n.also }),
      ...(folder && n && { ...claiming(n), ...stateOf(folder, n) }),
    })),
  }));
  unique(modules.map((m) => m.title), '阶段');
  for (const m of modules) unique(m.nodes.map((n) => n.title), `「${m.title}」里的节点`);
  return modules;
}

// ---- 阿尔法 ----

const decode = (s) => s.replace(/&(?:#(\d+)|#x([\da-f]+)|(amp|lt|gt|quot|nbsp));/gi, (_, dec, hex, name) =>
  name ? { amp: '&', lt: '<', gt: '>', quot: '"', nbsp: ' ' }[name.toLowerCase()] : String.fromCodePoint(dec ? Number(dec) : parseInt(hex, 16)));

// 网页里还有登录人的姓名和律所，所以只取任务组和任务的名称，其余一概不带出去。
export function readAlpha(input) {
  const path = fullPath(input);
  if (!existsSync(path)) throw new Error(`找不到：${path}`);
  if (!statSync(path).isFile()) throw new Error('请给网页文件，不是文件夹');
  const groups = [];
  let heading = false;
  for (const [, cls, raw] of readFileSync(path, 'utf8').matchAll(/\sclass="([^"]*)"[^>]*>([^<]*)/g)) {
    const has = (name) => cls.split(/\s+/).includes(name);
    const text = nfc(decode(raw));
    if (has('task-title')) heading = true;
    else if (heading && has('title') && text) {
      groups.push({ title: text, tasks: [], expected: null });
      heading = false;
    } else if (groups.length && has('total')) groups.at(-1).expected ??= Number(/\d+/.exec(text)?.[0] ?? 0);
    else if (groups.length && has('task-name') && text) groups.at(-1).tasks.push(text);
  }
  if (!groups.length) throw new Error('这个网页里找不到任务组。请在阿尔法里打开流程的任务列表，再把网页保存下来');
  return groups;
}

