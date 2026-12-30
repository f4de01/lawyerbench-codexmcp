// 律师工作台：本地 stdio MCP 服务，只用 Node 自带的模块。案件都是本机文件夹，读写在 store.mjs，出文书在 documents.mjs。
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { createInterface } from 'node:readline';
import { claim, claimAll, elsewhere, pendingText, propose, undo } from './claims.mjs';
import { STYLES } from './docx.mjs';
import { addNote, asks, brief, caseFile, decide, dropNote, due, garbledText, openFile, overview, readDoc, search, waitingFiles, weigh, writeDocument } from './documents.mjs';
import { allFiles, docsOf } from './evidence.mjs';
import { first, lacks, reading, start, stop } from './intake.mjs';
import { paged, readContent } from './read.mjs';
import { INBOX, KINDS, LOCAL_ONLY, SCAN_MODES, caseFiles, checkModules, claiming, countFiles, createCase, deleteCase, findCase, graphNames, importFiles, keepOld, loadCases, nfc, ocrFor, readAlpha, readGraph, removeCase, removedCases, repairNames, restoreCase, scanMode, sentPages, setScanMode, sortFiles, updateCase, where, writeGraph, writing } from './store.mjs';

const CARD = 'ui://lawyerbench/card.html';
const MIME = 'text/html;profile=mcp-app';
const VERSIONS = ['2025-11-25', '2025-06-18', '2025-03-26', '2024-11-05'];
const local = (name) => readFileSync(new URL(name, import.meta.url), 'utf8');
const ICON = local('./assets/icon.svg').trim();
const VERSION = JSON.parse(local('./manifest.json')).version;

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
  // 材料还没有的先跳过；都没有，仍从最前面那份来
  const next = todo.find((x) => x.nodes.some((n) => !lack.get(n)?.length)) ?? todo[0];
  return {
    name: c.name,
    total: items.length,
    done: items.filter((x) => x.nodes[0].state === 'done').length,
    draft: items.filter((x) => x.nodes[0].state === 'draft').length,
    next: next ? { module: next.module, titles: next.nodes.map((n) => n.title) } : null,
  };
}

const nextLine = ({ total, next }) => {
  if (!total) return '还没有节点图';
  if (!next) return '没有下一份了';
  return next.titles.length > 1 ? `下一份要先选：${next.titles.map((t) => `《${t}》`).join('或')}` : `下一份《${next.titles[0]}》`;
};
const line = (s) => `${s.name}：${s.total ? `要出 ${s.total} 份，完成 ${s.done}，有标黄 ${s.draft}；` : ''}${nextLine(s)}`;

// 面板和 Codex 的模型都读 data；标黄只给每处的位置，太多时截断。
const one = (c, said, list) => {
  const waiting = caseFiles(c, INBOX).slice(0, 5).map((f) => f.name);
  const lack = lacks(c);
  const modules = c.modules.map((m) => ({ ...m, nodes: m.nodes.map((node) => {
    const { hash, on, used, yellow, refused, ...n } = node;
    const miss = lack.get(node);
    const late = due(c, { ...n, used, yellow });
    const ask = asks(c, { ...n, used });
    return { ...n, ...(yellow.length && { yellow: yellow.length }), ...(miss && (miss.length ? { lacks: miss.join('、') } : { ready: true })), ...(late.length && { due: late }), ...(ask.length && { ask }) };
  }) }));
  return {
    text: [said, line(summary(c))].filter(Boolean).join('\n'),
    data: { case: { ...summary(c), folder: where(c), files: countFiles(c), ...(waiting.length && { waiting }), notes: c.notes, scans: scanMode(), sent: sentPages(c), ...reading(c, list), modules, ...(!modules.length && { graphs: graphNames() }) } },
  };
};
// 首页：全部案件，和移走的。
const home = (said, more) => {
  const { cases, broken } = loadCases();
  const list = cases.map(summary);
  const removed = removedCases().map((c) => c.name);
  const lines = [said, ...(list.length || broken.length ? [] : ['还没有案件。']), ...list.map(line), ...broken.map((b) => `${b.folder}：${b.error}`), removed.length && `已从列表移走：${removed.join('、')}`];
  return { text: lines.filter(Boolean).join('\n'), data: { cases: list, broken, removed, ...more } };
};
// 现在能出哪些，给模型看的。
function readyText(c) {
  const all = [...lacks(c)];
  if (!all.length) return '';
  const { left } = reading(c).reading;
  const names = (list) => list.map(([n]) => `《${n.title}》`).join('');
  const [can, maybe] = [false, true].map((x) => all.filter(([n, miss]) => !miss.length && !!n.conditional === x));
  const not = all.filter(([n, miss]) => miss.length && !n.conditional);
  return [
    `现在能出的（程序按文件名和开头几行认的${left ? `，还有 ${left} 个文件没看完` : ''}；律师问能出哪些时照这里答，拿不准的先打开材料核一下；律师要出没列在这里的，照样写）：${names(can) || '还没有'}`,
    maybe.length && `材料里有线索，本案有这种情形才出：${names(maybe)}`,
    not.length && `还没认出材料的${not.length > 8 ? `（共 ${not.length} 份，先列 8 份）` : ''}：\n${not.slice(0, 8).map(([n, miss]) => `- 《${n.title}》：${miss.join('、')}`).join('\n')}`,
  ].filter(Boolean).join('\n');
}
const look = (c) => [overview(c, line(summary(c))), readyText(c), garbledText(c), waitingText(c)].filter(Boolean).join('\n');

const nodeLine = (n) => {
  const marks = [n.skip && '本案不需要', n.conditional && '有这种情形才出', n.choice && `选一份：${n.choice}`, n.state === 'draft' && `标黄 ${n.yellow.length} 处`, n.state === 'done' && (n.elsewhere ? '在别处完成' : '完成'), n.maybe && '可能已办好，等律师确认'];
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

// 按名称找节点。
function locate(c, title, module) {
  const want = nfc(title);
  const hits = c.modules.filter((m) => !module || m.title === nfc(module)).flatMap((m) => m.nodes.filter((n) => n.title === want).map((node) => ({ m, node })));
  if (!hits.length) throw new Error(`图里没有《${want}》。有这些，用户说的多半是其中一份：${c.modules.flatMap((m) => m.nodes.map((n) => `《${n.title}》`)).join('')}`);
  if (hits.length > 1 && !module) throw new Error(`几个模块里都有《${want}》，请带 module：${hits.map((h) => h.m.title).join('、')}`);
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
        if (!now.modules.length) throw new Error('还没有节点图，先载入');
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
const caseName = text('案件名称，可只写一部分');
const basis = text('这段话的依据：「依据：名称」或文件路径（要是已核对的或 values 里的，值写在这段话里）、法条（如《企业破产法》第二十五条）或「律师：原话」。自己拟的不写；取料时说了可以写「通行做法」的才写它');
const marks = {
  conditional: flag('有这种情形才出'),
  choice: text('几份里选一份：同一模块里同组的写同一个组名'),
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
        const c = findCase(args.case);
        start(c);
        return one(c, outline(c), args.files);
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
          node: text('这个文件是图上哪一份的成品，写节点名称。只能指一个文件'), module: text('几个模块里有同名节点时才给'),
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
      const sorted = files.length ? sortFiles(c, files) : null;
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
      path: text('列出的文件路径，如 材料/裁定书.pdf；或阿尔法网页的完整路径'),
      find: { type: 'array', items: { type: 'string' }, description: '要找的几种说法，不计空格' },
      page: { type: 'integer', description: '接着读下一页时给' },
    },
    required: [],
    readOnly: true,
    async run(args) {
      if (args.path && !args.case) return { text: alphaText(readAlpha(args.path)) };
      const c = findCase(args.case);
      if (args.find?.length) return { text: paged(await search(c, args.find), args.page) };
      const path = args.path && caseFile(c, args.path);
      const doc = path && docsOf(c).find(({ n }) => join(c.folder, ...n.file.split('/')) === path);
      if (doc) return { text: paged(readDoc(c, doc.n), args.page) };
      if (path) return { content: await readContent(path, args.page, ocrFor(c)) };
      return { text: [...[...allFiles(c), ...waitingFiles(c)].map((f) => f.name), ...docsOf(c).map(({ n }) => n.file)].join('\n') || '案件里还没有文件。' };
    },
  },
  load_graph: {
    title: '载入节点图',
    description: '给案件载入节点图。用现成的图给 graph；没有合适的，就按用户的描述、手册指南、空白模板或阿尔法流程写 modules。两个都不给，就列出现成的图。要把案件现在的图存下来给以后的同类案件用，给 save_as。' +
      '一个节点就是一份文书，按办理顺序排。不产出文书的任务不建节点，另外列给用户看。',
    properties: {
      case: caseName,
      graph: text('现成的图的名称'),
      modules: {
        type: 'array',
        items: {
          type: 'object',
          properties: {
            title: text('模块名称'),
            nodes: {
              type: 'array',
              items: { type: 'object', properties: { title: text('文书名称'), ...marks, deadline: text('法定期限的原文和出处，不计算日期') }, required: ['title'] },
            },
          },
          required: ['title', 'nodes'],
        },
      },
      save_as: text('存成什么名称，写案件类型，不写当事人。不带进度'),
      replace: flag('用户同意丢掉对不上的进度、或覆盖同名的图时才给 true'),
    },
    required: ['case'],
    run(args) {
      if (args.save_as) {
        const c = findCase(args.case);
        if (!c.modules.length) throw new Error('这个案件还没有节点图');
        return one(c, `已存为「${writeGraph(args.save_as, c.modules, args.replace)}」。`);
      }
      if (!args.graph && !args.modules) return { text: `现成的图：${graphNames().join('、')}`, data: { graphs: graphNames() } };
      if (args.graph && args.modules) throw new Error('graph 和 modules 只给一个');
      const modules = args.graph ? readGraph(args.graph) : checkModules(args.modules);
      if (!modules.some((m) => m.nodes.length)) throw new Error('图里没有节点');
      return updateCase(args.case, (c) => {
        // 换图时，同一模块里同名节点的进度跟过来。
        const lost = [];
        for (const m of c.modules) {
          for (const n of m.nodes) {
            const same = modules.find((x) => x.title === m.title)?.nodes.find((x) => x.title === n.title);
            if (same) Object.assign(same, n.file && writing(n), claiming(n), n.skip && { skip: true });
            else if (n.state !== 'todo') lost.push(n.title);
          }
        }
        if (lost.length && !args.replace) throw new Error(`新图里没有这些已有进度的节点：${some(lost)}。先问用户要不要换`);
        if (lost.length) keepOld(c);
        c.modules = checkModules(modules, c.folder);
        return one(c, `已载入 ${c.modules.length} 个模块、${c.modules.reduce((sum, m) => sum + m.nodes.length, 0)} 个节点。${countFiles(c).材料 ? '材料里可能有图上某一份已办好的成品，用 import_files 的 files 带 node 报上来，请律师确认。' : ''}`);
      });
    },
  },
  edit_node: {
    title: '编辑节点',
    description: '在案件的节点图上加、删一个节点，或改它的标记（set）。只改图，不动文件。律师说某一份已经办好，给 state: done，有文件的带 file；认错了、要重新写，给 state: todo。',
    properties: {
      case: caseName,
      action: { type: 'string', enum: ['add', 'remove', 'set'] },
      module: text('模块名称'),
      title: text('节点名称，即文书名称'),
      after: text('加在哪个节点后面；不给就加在模块末尾'),
      ...marks,
      skip: flag('本案不需要'),
      state: { type: 'string', enum: ['todo', 'done'], description: 'done：律师说这份已经办好，律师说了才给。todo：改回未出，或律师说认出的不对；下次从空白模板重新写，已有的文件留着' },
      file: text('state 是 done 时，成品是「材料」里的哪个文件；会复制进「文书」，原来的不动。没有文件的不给，记为在别处完成'),
    },
    required: ['case', 'action', 'module', 'title'],
    run: (args) => updateCase(args.case, (c) => {
      const m = c.modules.find((x) => x.title === args.module);
      if (!m) throw new Error(`没有这个模块。现有：${c.modules.map((x) => x.title).join('、')}`);
      const title = String(args.title ?? '').normalize('NFC').trim();
      const find = (t) => m.nodes.findIndex((n) => n.title === t);
      const at = find(title);
      if (args.action === 'add') {
        if (!title) throw new Error('节点名称不能为空');
        if (at >= 0) throw new Error(`「${m.title}」里已有《${title}》`);
        const before = args.after ? find(args.after) : m.nodes.length - 1;
        if (args.after && before < 0) throw new Error(`「${m.title}」里没有《${args.after}》`);
        m.nodes.splice(before + 1, 0, { title });
      } else if (at < 0) throw new Error(`「${m.title}」里没有《${title}》`);
      else if (args.action === 'remove') m.nodes.splice(at, 1);
      else if (args.action !== 'set') throw new Error('action 只能是 add、remove 或 set');
      if (args.action !== 'remove') {
        const node = m.nodes[find(title)];
        for (const key of ['conditional', 'choice', 'skip']) if (args[key] !== undefined) node[key] = args[key];
        if (args.state === 'todo') undo(node);
        else if (args.state === 'done') args.file ? claim(c, m, node, args.file) : elsewhere(m, node);
      }
      c.modules = checkModules(c.modules, c.folder);
      return one(c, `${{ add: '已加上', remove: '已删去', set: '已改好' }[args.action]}《${title}》。`);
    }),
  },
  case_overview: {
    title: '案件总览',
    description: '读一个案件的总览：进度、已出的文书和标黄处、等律师定的事、律师定过的和交代过的要求。新对话接手案件时先调它，核对文书是否出好也用它。律师只说「接着办」「继续」的，先汇报进度、标黄项和等律师定的事，再问要不要写下一份，不要直接写。' +
      '几处说法不一致、律师定下以哪个为准时给 decide，程序会把还黄着的 Word 改好；律师提出以后都要照办的要求时给 note。只记律师说的。律师要换扫描件的读法时给 scans，全部案件都照它。',
    properties: {
      case: caseName,
      decide: { type: 'array', items: { type: 'object', properties: { name: text('名称，照「等律师定的」里的写'), value: text('律师定的值') }, required: ['name', 'value'] } },
      note: text('律师的要求，一句话'),
      forget: text('律师取消某条要求时，写那条里的几个字'),
      scans: { type: 'string', enum: SCAN_MODES, description: '扫描件和照片怎么读。本地优先：先在本机识别，认不清的页才由模型看图；只用本地：工作台不给图片，你也不要用别的办法看图' },
    },
    required: ['case'],
    run(args) {
      if (args.scans) setScanMode(args.scans);
      let said = [];
      const c = !args.decide?.length && !args.note && !args.forget ? findCase(args.case) : updateCase(args.case, (now) => {
        if (args.decide?.length) said = decide(now, args.decide);
        if (args.note) addNote(now, args.note);
        if (args.forget) dropNote(now, args.forget);
      });
      const now = findCase((c ?? findCase(args.case)).name);
      return { text: [...said, look(now)].join('\n'), data: { ...one(now).data, ...(said.length && { said: said.join('；') }) } };
    },
  },
  next_step: {
    title: '取料写文书',
    description: '写一份文书之前调用，给出底稿清单、规矩、已核对的信息和文件列表，写好后用 write_document 交。不给 title 就是图上的下一份；律师点名哪份就给哪份，前面的没出也能写；给已出的文书就是改它。' +
      '由写文书的子 agent 来调；主对话只派子 agent，派不了才自己调。',
    properties: {
      case: caseName,
      title: text('文书名称；几份里选一份时，填用户选的那份'),
      module: text('模块名称，几个模块里有同名文书时才给'),
      template: text('案件「模板」里的文件，没有自动对上时才给'),
      page: { type: 'integer', description: '接着读下一页时给' },
    },
    required: ['case'],
    readOnly: true,
    async run(args) {
      const c = findCase(args.case);
      if (!c.modules.length) throw new Error('还没有节点图，先载入节点图');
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
      module: text('模块名称，几个模块里有同名文书时才给'),
      base: text('next_step 给的 base，原样写'),
      values: {
        type: 'array',
        description: '这次新查到、写进正文的值，一个值一条。名单一项一条，name 相同。说法不一致的各写一条，name 相同',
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
          'insert 在这一段后面加一段 text；insert_row 在这一行后面照样加 rows；delete_row 删这一行；leave 空格子不标黄',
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
          done.confirm && `请律师确认（这句没有标黄，要原话带给律师）：${done.confirm}`,
          done.loose && `其中 ${done.loose} 段是自己拟的或依据对不上，工具整段标了黄。确有依据的才补 basis 再写一次，其余留给律师定。`,
          done.missing.length && `没找到或不适用的：${done.missing.map((x) => x.name).join('、')}`,
          done.passed.length && `和法院文书不一致，没有采用（告诉律师一句）：\n${say(done.passed)}`,
          done.spoken.length && `照律师的话写的：\n${say(done.spoken)}`,
          ask.length && `等律师定的，面板上也列着，点一个就改好：\n${ask.map((a) => `- ${a.name}：${a.options.map((o) => `「${o.value}」（${o.source}）`).join('、')}`).join('\n')}`,
          '如果你是子 agent，只交回三样：一两句结果（带上等律师定的事和请律师确认的话）、标黄项、文件位置。',
        ].filter(Boolean).join('\n'),
      };
    },
  },
  open_document: {
    title: '打开文书',
    description: '用电脑默认的程序（如 Word）打开一份已出的文书。',
    properties: { case: caseName, title: text('文书名称'), module: text('模块名称，几个模块里有同名文书时才给') },
    required: ['case', 'title'],
    readOnly: true,
    async run(args) {
      const c = findCase(args.case);
      const { node } = locate(c, args.title, args.module);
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
    instructions: '办案顺序：新建案件、导入材料、载入节点图、下一步。案件办到一半的，载入图后先认出已办好的，请律师确认，再写下一份。律师要的是少操作，能自己判断的不要问。只说「接着办」的例外：先汇报进度，问要不要写下一份。' +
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
