// 把材料读成文字，扫描件和照片读成图片，交给客户端的模型看。
import { createHash, randomUUID } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, statSync, writeFileSync } from 'node:fs';
import { basename, dirname, extname, join } from 'node:path';
import { deflateSync, inflateSync } from 'node:zlib';
import { all, attr, crc32, kid, kids, openDocx, parseXml, plainText, rawText, unzip } from './docx.mjs';
import { recognize } from './ocr.mjs';
import { moveInto } from './store.mjs';

const PAGE = 8000; // Codex 会截断太长的工具输出，中文大约到这个字数还安全
const IMAGE = { '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.png': 'image/png', '.webp': 'image/webp', '.gif': 'image/gif' };

// 长文字按行分页。
export function paged(text, page = 1) {
  const pages = [''];
  for (const line of text.split('\n').flatMap((l) => l.match(/[^]{1,8000}/g) ?? [''])) {
    if (pages.at(-1).length + line.length > PAGE) pages.push('');
    pages[pages.length - 1] += `${line}\n`;
  }
  const n = Math.min(Math.max(1, Math.trunc(page) || 1), pages.length);
  return pages[n - 1] + (n < pages.length ? `（共 ${pages.length} 页，这是第 ${n} 页，还没完：再带 page: ${n + 1} 读下一页）` : '');
}

// ---- Excel ----

const DAY = 86400000;
const dateFormat = (id, code) => (id >= 14 && id <= 17) || id === 22 || (id >= 27 && id <= 36) || (id >= 50 && id <= 58)
  || /[yd]/i.test((code ?? '').replace(/"[^"]*"|\[[^\]]*\]|\\./g, ''));
const column = (ref) => (ref ? [...ref.replace(/\d/g, '')].reduce((n, x) => n * 26 + x.charCodeAt(0) - 64, 0) - 1 : undefined);
function sheetText(buf) {
  const files = unzip(buf);
  const xml = (name) => parseXml((files.get(name) ?? Buffer.from('')).toString('utf8'));
  const strings = all(xml('xl/sharedStrings.xml'), 'si').map((si) => all(si, 't').filter((t) => t.up.tag !== 'rPh').map(rawText).join(''));
  const styles = xml('xl/styles.xml');
  const codes = new Map(all(styles, 'numFmt').map((n) => [attr(n, 'numFmtId'), attr(n, 'formatCode')]));
  const dates = (kid(all(styles, 'styleSheet')[0] ?? { kids: [] }, 'cellXfs')?.kids ?? []).filter((x) => x.tag === 'xf')
    .map((x) => dateFormat(Number(attr(x, 'numFmtId')), codes.get(attr(x, 'numFmtId'))));
  const book = xml('xl/workbook.xml');
  const epoch = Date.UTC(...(['1', 'true'].includes(attr(all(book, 'workbookPr')[0], 'date1904')) ? [1904, 0, 1] : [1899, 11, 30]));
  const targets = new Map(all(xml('xl/_rels/workbook.xml.rels'), 'Relationship').map((r) => [attr(r, 'Id'), attr(r, 'Target')]));
  const value = (c) => {
    const v = kid(c, 'v') ? rawText(kid(c, 'v')) : '';
    const type = attr(c, 't');
    if (type === 's') return strings[v] ?? '';
    if (type === 'inlineStr') return all(c, 't').map(rawText).join('');
    if (v === '' && kid(c, 'f')) return `=${rawText(kid(c, 'f'))}`; // 存盘时没算出结果，只有公式
    if (!type && v !== '' && dates[attr(c, 's')]) return new Date(epoch + Number(v) * DAY).toISOString().slice(0, 10);
    return v;
  };
  return all(book, 'sheet').map((s) => {
    const target = targets.get(attr(s, 'r:id')) ?? '';
    const rows = all(xml(target.startsWith('/') ? target.slice(1) : `xl/${target}`), 'row');
    return [`# 工作表：${attr(s, 'name')}`, ...rows.map((r) => {
      const cells = [];
      for (const c of kids(r, 'c')) cells[column(attr(c, 'r')) ?? cells.length] = value(c).replace(/\s+/g, ' '); // 空格子不在文件里，照列号留出来
      return `${attr(r, 'r') ?? ''}行 ${Array.from(cells, (x) => x ?? '').join(' | ')}`;
    })].join('\n');
  }).join('\n');
}

// ---- PDF ----

let pdfjs;
async function openPdf(data) {
  if (!pdfjs) {
    const log = console.log;
    console.log = () => {}; // 标准输出是协议专用的，不能让它的提示混进去
    pdfjs = await import('./pdfjs/pdf.min.mjs').finally(() => { console.log = log; });
    pdfjs.GlobalWorkerOptions.workerSrc = new URL('./pdfjs/pdf.worker.min.mjs', import.meta.url).href;
  }
  // Node 里它按本机路径读 cMap，不认 file:// 网址
  const { fileURLToPath } = await import('node:url');
  return pdfjs.getDocument({ data: new Uint8Array(data), verbosity: 0, isEvalSupported: false, disableFontFace: true, cMapUrl: fileURLToPath(new URL('./pdfjs/cmaps/', import.meta.url)), cMapPacked: true }).promise;
}
// 有些 PDF 把「人」「民」存成长得一样的部首字，不换回来就搜不到。
const RADICAL = Object.fromEntries('⺟母⺠民⻁虎⻄西⻅见⻆角⻉贝⻋车⻑長⻓长⻔门⻘青⻙韦⻚页⻛风⻜飞⻝食⻢马⻣骨⻤鬼⻥鱼⻦鸟⻨麦⻩黄⻬齐⻮齿⻰龙⻳龟'.match(/../gu).map((x) => [...x]));
const plain = (s) => s.replace(/[\u2f00-\u2fdf]/g, (c) => c.normalize('NFKC')).replace(/[\u2e80-\u2eff]/g, (c) => RADICAL[c] ?? c);
async function pageText(page) {
  const { items } = await page.getTextContent();
  let out = '';
  let y = null;
  let edge = 0;
  for (const { str, transform, width, hasEOL } of items) {
    if (str) {
      if (y !== null && !out.endsWith('\n')) {
        if (Math.abs(transform[5] - y) > 4) out += '\n';
        else if (transform[4] - edge > 6) out += ' ';
      }
      out += str;
      y = transform[5];
      edge = transform[4] + width;
    }
    if (hasEOL) out += '\n';
  }
  return plain(out.replace(/\n{2,}/g, '\n').trim());
}

const chunk = (type, data) => {
  const body = Buffer.concat([Buffer.from(type), data]);
  const [size, sum] = [Buffer.alloc(4), Buffer.alloc(4)];
  size.writeUInt32BE(data.length);
  sum.writeUInt32BE(crc32(body));
  return Buffer.concat([size, body, sum]);
};
// 取一点的灰度。kind 1 是黑白，2 是 RGB，3 是 RGBA。
function grayOf({ data, width, kind }) {
  const bytes = { 1: 0, 2: 3, 3: 4 }[kind];
  const line = (width + 7) >> 3;
  return (x, y) => {
    if (!bytes) return (data[y * line + (x >> 3)] >> (7 - (x & 7))) & 1 ? 255 : 0;
    const i = (y * width + x) * bytes;
    return (data[i] * 77 + data[i + 1] * 150 + data[i + 2] * 29) >> 8;
  };
}
// 灰度图缩成 16 级的 PNG：字看得清，体积小。turn 是页面要顺时针转的度数。
function toPng({ data, width, height }, side, turn) {
  const scale = Math.max(1, Math.max(width, height) / side);
  const [w, h] = [width, height].map((x) => Math.max(1, Math.floor(x / scale)));
  const small = new Uint8Array(w * h);
  for (let y = 0; y < h; y++) {
    const [y0, y1] = [Math.floor(y * scale), Math.max(Math.floor(y * scale) + 1, Math.floor((y + 1) * scale))];
    for (let x = 0; x < w; x++) {
      const [x0, x1] = [Math.floor(x * scale), Math.max(Math.floor(x * scale) + 1, Math.floor((x + 1) * scale))];
      let sum = 0;
      for (let b = y0; b < y1; b++) for (let a = x0; a < x1; a++) sum += data[b * width + a];
      small[y * w + x] = sum / ((y1 - y0) * (x1 - x0)) / 16;
    }
  }
  const side90 = turn % 180 !== 0;
  const [W, H] = side90 ? [h, w] : [w, h];
  const at = { 0: (x, y) => y * w + x, 90: (x, y) => (h - 1 - x) * w + y, 180: (x, y) => (h - 1 - y) * w + (w - 1 - x), 270: (x, y) => x * w + (w - 1 - y) }[turn] ?? ((x, y) => y * w + x);
  const stride = (W + 1) >> 1;
  const raw = Buffer.alloc((stride + 1) * H);
  for (let y = 0; y < H; y++) for (let x = 0; x < W; x++) raw[y * (stride + 1) + 1 + (x >> 1)] |= small[at(x, y)] << (x & 1 ? 0 : 4);
  const head = Buffer.alloc(13);
  head.writeUInt32BE(W, 0);
  head.writeUInt32BE(H, 4);
  head[8] = 4; // 每点 4 位，灰度
  return Buffer.concat([Buffer.from('\x89PNG\r\n\x1a\n', 'latin1'), chunk('IHDR', head), chunk('IDAT', deflateSync(raw)), chunk('IEND', Buffer.alloc(0))]);
}
// Claude 桌面端一次工具结果最多约 1 MB，图片要压在这以下。
function fitPng(img) {
  for (const side of [1600, 1200, 900]) {
    const png = toPng(img, side, img.turn);
    if (png.length < 600000 || side === 900) return png;
  }
}
// 把一页上的图照原来的位置拼成一张：有的扫描件一页切成几条，或把字单独存成黑白蒙版。
async function pageImage(page) {
  const { OPS } = pdfjs;
  const { fnArray, argsArray } = await page.getOperatorList();
  const mul = ([a, b, c, d, e, f], [g, h, i, j, k, l]) => [a * g + c * h, b * g + d * h, a * i + c * j, b * i + d * j, a * k + c * l + e, b * k + d * l + f];
  const load = (id) => new Promise((done) => (id.startsWith('g_') ? page.commonObjs : page.objs).get(id, done));
  const found = [];
  const saved = [];
  let at = [1, 0, 0, 1, 0, 0];
  const add = async (img, mask, m = at) => {
    if (typeof img?.data === 'string') img = { ...img, ...await load(img.data) };
    if (img?.data) found.push({ ...img, mask, m, kind: mask ? 1 : img.kind });
  };
  for (let i = 0; i < fnArray.length; i++) {
    const args = argsArray[i];
    switch (fnArray[i]) {
      case OPS.save: saved.push(at); break;
      case OPS.paintFormXObjectBegin: saved.push(at); if (args[0]) at = mul(at, args[0]); break;
      case OPS.restore: case OPS.paintFormXObjectEnd: at = saved.pop() ?? at; break;
      case OPS.transform: at = mul(at, args); break;
      case OPS.paintImageXObject: await add(await load(args[0])); break;
      case OPS.paintInlineImageXObject: await add(args[0]); break;
      case OPS.paintImageMaskXObject: await add(args[0], true); break;
      case OPS.paintImageMaskXObjectGroup: for (const x of args[0]) await add(x, true, mul(at, x.transform)); break;
    }
  }
  if (!found.length) return null;
  const box = ([a, b, c, d, e, f]) => [e + Math.min(0, a, c, a + c), f + Math.min(0, b, d, b + d), e + Math.max(0, a, c, a + c), f + Math.max(0, b, d, b + d)];
  const boxes = found.map((x) => box(x.m));
  const [x0, y0, x1, y1] = [0, 1, 2, 3].map((k) => Math[k < 2 ? 'min' : 'max'](...boxes.map((b) => b[k])));
  const scale = Math.min(3200 / Math.max(x1 - x0, y1 - y0), Math.max(...found.map(({ m, width, height }) => Math.max(width / Math.hypot(m[0], m[1]), height / Math.hypot(m[2], m[3])))));
  const [width, height] = [x1 - x0, y1 - y0].map((x) => Math.max(1, Math.round(x * scale)));
  const data = new Uint8Array(width * height).fill(255);
  found.forEach((img, n) => {
    const [a, b, c, d, e, f] = img.m;
    const det = a * d - b * c;
    const gray = grayOf(img);
    const [l, r] = [boxes[n][0], boxes[n][2]].map((x) => Math.round((x - x0) * scale));
    const [t, u] = [boxes[n][3], boxes[n][1]].map((y) => Math.round((y1 - y) * scale));
    for (let y = t; y < u; y++) for (let x = l; x < r; x++) {
      const [px, py] = [x0 + (x + 0.5) / scale - e, y1 - (y + 0.5) / scale - f];
      const ix = Math.floor(((d * px - c * py) / det) * img.width);
      const iy = Math.floor((1 - (a * py - b * px) / det) * img.height);
      if (ix < 0 || iy < 0 || ix >= img.width || iy >= img.height) continue;
      const v = gray(ix, iy);
      if (!img.mask || !v) data[y * width + x] = v; // 蒙版上是 1 的地方透明
    }
  });
  return { data, width, height, turn: page.rotate };
}
// 手机竖着拍的照片，常常像素是横的，另记着要转多少度（EXIF 里的 Orientation）。
function turnOf(jpeg) {
  for (let at = 2; at + 20 < jpeg.length && jpeg[at] === 0xff && jpeg[at + 1] !== 0xda; at += 2 + jpeg.readUInt16BE(at + 2)) {
    if (jpeg[at + 1] !== 0xe1 || jpeg.toString('latin1', at + 4, at + 8) !== 'Exif') continue;
    const tiff = jpeg.subarray(at + 10, at + 2 + jpeg.readUInt16BE(at + 2));
    const little = tiff[0] === 0x49;
    const u16 = (i) => (i + 2 > tiff.length ? 0 : little ? tiff.readUInt16LE(i) : tiff.readUInt16BE(i));
    const first = u16(little ? 4 : 6);
    for (let i = 0; i < u16(first); i++) if (u16(first + 2 + i * 12) === 0x112) return { 3: 180, 6: 90, 8: 270 }[u16(first + 10 + i * 12)] ?? 0;
  }
  return 0;
}
// 照片借 PDF 组件解开：包一层最简单的 PDF。
function wrapJpeg(jpeg) {
  let at = 2;
  while (at + 9 < jpeg.length && !(jpeg[at + 1] >= 0xc0 && jpeg[at + 1] <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(jpeg[at + 1]))) at += 2 + jpeg.readUInt16BE(at + 2);
  if (at + 9 >= jpeg.length) throw new Error('这张照片读不出来');
  const [height, width] = [jpeg.readUInt16BE(at + 5), jpeg.readUInt16BE(at + 7)];
  const color = { 1: '/DeviceGray', 4: '/DeviceCMYK' }[jpeg[at + 9]] ?? '/DeviceRGB';
  const draw = `${width} 0 0 ${height} 0 0 cm /I Do`;
  return Buffer.concat([Buffer.from('%PDF-1.4\n1 0 obj<</Type/Catalog/Pages 2 0 R>>endobj\n2 0 obj<</Type/Pages/Kids[3 0 R]/Count 1>>endobj\n' +
    `3 0 obj<</Type/Page/Parent 2 0 R/MediaBox[0 0 ${width} ${height}]/Rotate ${turnOf(jpeg)}/Contents 4 0 R/Resources<</XObject<</I 5 0 R>>>>>>endobj\n4 0 obj<</Length ${draw.length}>>stream\n${draw}\nendstream endobj\n` +
    `5 0 obj<</Type/XObject/Subtype/Image/Width ${width}/Height ${height}/ColorSpace${color}/BitsPerComponent 8/Filter/DCTDecode/Length ${jpeg.length}>>stream\n`), jpeg,
  Buffer.from('\nendstream endobj\ntrailer<</Root 1 0 R/Size 6>>\n')]);
}
// PNG 解成灰度，透明的地方当白纸。
function readPng(png) {
  const parts = [];
  let palette;
  let clear = [];
  for (let at = 8; at + 8 <= png.length; at += 12 + png.readUInt32BE(at)) {
    const [type, body] = [png.toString('latin1', at + 4, at + 8), png.subarray(at + 8, at + 8 + png.readUInt32BE(at))];
    if (type === 'PLTE') palette = body;
    else if (type === 'tRNS') clear = body;
    else if (type === 'IDAT') parts.push(body);
  }
  const [width, height, bits, color, laced] = [png.readUInt32BE(16), png.readUInt32BE(20), png[24], png[25], png[28]];
  if (laced) throw new Error('这种 PNG（隔行存的）读不了');
  const channels = { 0: 1, 2: 3, 3: 1, 4: 2, 6: 4 }[color];
  const [line, step] = [Math.ceil((width * channels * bits) / 8), Math.max(1, (channels * bits) >> 3)];
  const raw = inflateSync(Buffer.concat(parts));
  const data = new Uint8Array(width * height);
  let above = new Uint8Array(line);
  for (let y = 0; y < height; y++) {
    const filter = raw[y * (line + 1)];
    const row = raw.subarray(y * (line + 1) + 1, (y + 1) * (line + 1));
    for (let i = 0; i < line; i++) {
      const [a, b, c] = [i < step ? 0 : row[i - step], above[i], i < step ? 0 : above[i - step]];
      const [pa, pb, pc] = [Math.abs(b - c), Math.abs(a - c), Math.abs(a + b - 2 * c)];
      row[i] += [0, a, b, (a + b) >> 1, pa <= pb && pa <= pc ? a : pb <= pc ? b : c][filter];
    }
    above = row;
    const get = (x, k) => (bits === 16 ? row[(x * channels + k) * 2] : bits === 8 ? row[x * channels + k]
      : (row[(x * bits) >> 3] >> (8 - bits - ((x * bits) & 7))) & ((1 << bits) - 1));
    for (let x = 0; x < width; x++) {
      const v = get(x, 0);
      const [r, g, b] = color === 3 ? palette.subarray(v * 3) : color & 2 ? [v, get(x, 1), get(x, 2)] : Array(3).fill(bits < 8 ? (v * 255) / ((1 << bits) - 1) : v);
      const alpha = color === 3 ? clear[v] ?? 255 : color & 4 ? get(x, channels - 1) : 255;
      data[y * width + x] = 255 + (((r * 77 + g * 150 + b * 29) / 256 - 255) * alpha) / 255;
    }
  }
  return { data, width, height, turn: 0 };
}

// 取一份 PDF 或一张照片的第几页的图，没有图的回 null。用到时才打开。
function pictures(path) {
  const ext = extname(path).toLowerCase();
  let doc;
  return {
    async page(n) {
      if (!doc) {
        if (ext !== '.pdf' && IMAGE[ext] !== 'image/jpeg' && ext !== '.png') throw new Error(`${ext} 图片要先另存为 JPG 或 PNG`);
        const buf = readFileSync(path);
        if (ext === '.png') return readPng(buf);
        doc = await openPdf(ext === '.pdf' ? buf : wrapJpeg(buf));
      }
      return pageImage(await doc.getPage(n));
    },
    close: () => doc?.destroy(),
  };
}

// ---- 本地识别 ----

// 把握低于这个数的字用 ⟪⟫ 标出来。清楚的数字几乎都在 0.98 以上，数字错一位就是另一个数，所以线划高些。
const sure = (ch, score) => score >= (/\d/.test(ch) ? 0.95 : 0.9) || !/[\p{L}\p{N}.,？]/u.test(ch);
const marked = (lines) => lines.map((line) => {
  const wide = line.some(([ch]) => /\p{Script=Han}/u.test(ch)); // 中文行里的括号、冒号，全角半角常认混
  return line.map(([ch, score]) => (sure(ch, score) ? (wide && { '(': '（', ')': '）', ':': '：' }[ch]) || ch : `⟪${ch}⟫`)).join('').replaceAll('⟫⟪', '');
}).join('\n').trim();

// 认得好不好，照标出来的字判断，回不好在哪；认得清的回空串。
// 线是用模拟扫描件定的：清楚的打印件没把握的字不到 1%，糊的在 3% 以上。
function poor(text) {
  if (!text) return '没认出字';
  if (/⟪[^⟫]*[\d？〇零一二三四五六七八九十壹贰叁肆伍陆柒捌玖拾佰仟][^⟫]*⟫|\d⟪|⟫\d/.test(text)) return '数字没把握';
  const count = (s) => s.match(/[\p{L}\p{N}]/gu)?.length ?? 0;
  return count(text.match(/⟪[^⟫]*⟫/g)?.join('') ?? '') > count(text) * 0.02 ? '没把握的字较多' : '';
}

// 识别过的存在案件文件夹里，一页一个文本文件，按文件内容认，改名、换对话都不用重来。
// ocr 见 store.mjs 的 ocrFor。到点还没认的回 null，下次接着认。没有图的回空串。
const hashes = new Map();
function kept(ocr, path, n, kind) {
  const { mtimeMs, size } = statSync(path);
  const stamp = `${path}|${mtimeMs}|${size}`;
  if (!hashes.has(stamp)) hashes.set(stamp, createHash('sha256').update(readFileSync(path)).digest('hex').slice(0, 16));
  return join(ocr.dir, `${hashes.get(stamp)}-${n}.${kind}`);
}
function keep(file, text) {
  if (!existsSync(join(dirname(dirname(file)), '案件.json'))) return text; // 认到一半，案件被删了
  mkdirSync(dirname(file), { recursive: true });
  const tmp = `${file}.${randomUUID()}.tmp`; // 同一页可能正被两处一起认
  writeFileSync(tmp, text);
  moveInto(tmp, file);
  return text;
}
const reading = new Map(); // 正在认的页：后台试读和对话要同一页时，只认一遍
async function recognized(ocr, path, n, pics) {
  const file = kept(ocr, path, n, 'txt');
  if (!existsSync(file)) await ocr.turn?.();
  if (reading.has(file)) return reading.get(file);
  if (existsSync(file)) return readFileSync(file, 'utf8');
  if (Date.now() > ocr.until) return null;
  const work = (async () => {
    const img = await pics.page(n);
    return keep(file, img ? marked(await recognize(img).catch((e) => { throw Object.assign(e, { ocr: true }); })) : '');
  })().finally(() => reading.delete(file));
  reading.set(file, work);
  return work;
}

// ---- 统一入口 ----

const cache = new Map(); // 路径 → 读过的文字，按页；文件变了就重读
const image = (data, mimeType) => ({ type: 'image', data: data.toString('base64'), mimeType });
const bare = (words) => words.replace(/\s/g, '').length < 20;

// 文件里本来就有的文字，PDF 一页一条，其余只有一条。照片是空串。
async function textPages(path) {
  const { mtimeMs, size } = statSync(path);
  const hit = cache.get(path);
  if (hit?.mtimeMs === mtimeMs && hit.size === size) return hit.pages;
  const buf = readFileSync(path);
  const ext = extname(path).toLowerCase();
  let pages = [''];
  if (ext === '.docx' || ext === '.docm') pages = [plainText(openDocx(buf))];
  else if (ext === '.xlsx' || ext === '.xlsm') pages = [sheetText(buf)];
  else if (ext === '.pdf') {
    const doc = await openPdf(buf);
    try {
      pages = [];
      for (let n = 1; n <= doc.numPages; n++) pages.push(await pageText(await doc.getPage(n)));
    } finally {
      await doc.destroy();
    }
  } else if (['.txt', '.md', '.csv', '.html', '.htm'].includes(ext)) {
    let text;
    try {
      text = new TextDecoder('utf-8', { fatal: true }).decode(buf);
    } catch {
      text = new TextDecoder('gb18030').decode(buf);
    }
    if (ext.startsWith('.htm')) text = text.replace(/<(script|style)[^]*?<\/\1>/gi, '').replace(/<[^>]+>/g, ' ').replace(/[ \t]+/g, ' ').replace(/\s*\n\s*/g, '\n');
    pages = [text];
  } else if (!IMAGE[ext]) throw new Error(`读不了 ${ext || '没有扩展名的文件'}。旧的 .doc、.xls 请在 Office 里另存为 .docx、.xlsx`);
  cache.set(path, { mtimeMs, size, pages });
  return pages;
}

// 读一份文件，回协议里的 content。给了 ocr 就先在本地识别；认不清、认不了的那页，准许 fallback 才给图。
export async function readContent(path, page = 1, ocr = null) {
  const ext = extname(path).toLowerCase();
  const photo = !!IMAGE[ext];
  const original = () => { // 小而正的图片原样给
    const buf = readFileSync(path);
    const ok = buf.length < 700000 && !(IMAGE[ext] === 'image/jpeg' && turnOf(buf));
    return ok && image(buf, IMAGE[ext]);
  };
  const pages = await textPages(path);
  if (ext !== '.pdf' && !photo) return [{ type: 'text', text: paged(pages[0], page) }];
  const from = Math.min(Math.max(1, Math.trunc(page) || 1), pages.length);
  const out = [];
  const say = (n, text) => out.push({ type: 'text', text: photo ? text : `【第 ${n} 页】${text}` });
  const pics = pictures(path);
  let to = from;
  try {
    for (let used = 0, images = 0; to <= pages.length; to++) {
      const words = pages[to - 1];
      const scanned = bare(words);
      if (to > from && (used + words.length > PAGE || (scanned && images && !ocr))) break; // 一次最多带一张图
      if (!scanned) {
        say(to, `\n${words}`);
        used += words.length;
        continue;
      }
      let why = '';
      if (ocr) {
        try {
          const text = await recognized(to > from ? ocr : { ...ocr, until: Infinity }, path, to, pics); // 每次至少认一页
          if (text === null || (to > from && used + text.length > PAGE)) break;
          why = ocr.fallback && poor(text);
          if (why) why = `本地识别得不清楚（${why}），`;
          else {
            say(to, text ? `本地识别的。⟪⟫ 里的字没把握：用到时照写（不带 ⟪⟫），不要自己猜改，写进文书会标黄。\n${text}` : words || '没有文字，也没认出字，多半是空白页；要用到这一页时请律师看原件');
            used += text.length;
            continue;
          }
        } catch (e) {
          why = `本地识别没有成功（${e.message}），请告诉律师。`;
          if (!ocr.fallback) {
            say(to, `${why}现在设的是「只用本地」，图片没有给你；律师同意让模型看图的话，可以改成「本地优先」。`);
            continue;
          }
        }
        if (images) break;
      }
      const picture = (photo && original()) || await pics.page(to);
      if (!photo || why) say(to, picture ? `${why || '扫描图，'}请看图` : words || '没有文字，也没有图，多半是空白页；要用到这一页时请看原件');
      if (picture) {
        out.push(picture.type ? picture : image(fitPng(picture), 'image/png'));
        images++;
        if (ocr) keep(kept(ocr, path, to, 'seen'), `${basename(path)}${pages.length > 1 ? ` 第${to}页` : ''}`);
      }
    }
  } finally {
    await pics.close();
  }
  if (to <= pages.length) out.push({ type: 'text', text: `（共 ${pages.length} 页，还没完：再带 page: ${to} 接着读）` });
  return out;
}

// 试着打开一份文件，看能不能读：回每页的字，scan 是扫描件认得怎样（ok、poor，fail 是本机认不了、只能看图）。
// 扫描的页按 upTo(第一页) 说的页数认，其余留着用到时再认。打不开就抛错。
export async function probe(path, ocr, upTo) {
  const texts = await textPages(path);
  const pages = texts.map((text) => ({ text }));
  const ext = extname(path).toLowerCase();
  if (ext !== '.pdf' && !IMAGE[ext]) return { pages, count: 1 };
  if (IMAGE[ext] && !['.jpg', '.jpeg', '.png'].includes(ext)) return { pages, count: 1, scan: 'fail' };
  const pics = pictures(path);
  let scan;
  try {
    for (let n = 1, max = 1; n <= Math.min(max, pages.length); n++) {
      if (bare(texts[n - 1])) {
        pages[n - 1].text = await recognized(ocr, path, n, pics) || texts[n - 1];
        scan ??= poor(pages[n - 1].text) ? 'poor' : 'ok';
      }
      if (n === 1) max = upTo(pages[0]);
    }
  } catch (e) {
    if (!e.ocr) throw e;
    scan = 'fail';
  } finally {
    await pics.close();
  }
  return { pages, count: pages.length, scan };
}

// 给检索用，一页一条。how：没有是原有文字，ocr 是识别的，look 要看图，fail 认不了又不许看图，wait 这次没来得及认。
// seen：认不清，但模型已经看过这一页的图。
// only 是只要哪几页，空的是全要；不要的不认，how 是 skip。
export async function filePages(path, ocr, only = []) {
  const pages = await textPages(path);
  const ext = extname(path).toLowerCase();
  if (ext !== '.pdf' && !IMAGE[ext]) return [{ text: pages[0] }];
  const pics = pictures(path);
  const out = [];
  try {
    for (let n = 1; n <= pages.length; n++) {
      const text = pages[n - 1];
      if (!bare(text)) out.push({ text });
      else if (only.length && !only.includes(n)) out.push({ text: '', how: 'skip' });
      else if (!ocr) out.push({ text, how: 'look' });
      else {
        const read = await recognized(ocr, path, n, pics).catch(() => undefined);
        const seen = ocr.fallback && existsSync(kept(ocr, path, n, 'seen'));
        if (read === undefined) out.push({ text, how: ocr.fallback ? 'look' : 'fail', seen });
        else if (read === null) out.push({ text, how: 'wait' });
        else out.push({ text: read || text, how: 'ocr', seen, poor: ocr.fallback && !!read && !!poor(read) });
      }
    }
  } finally {
    await pics.close();
  }
  return out;
}
