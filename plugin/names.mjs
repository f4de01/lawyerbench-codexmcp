// 压缩包里的中文名：Mac 打的包用 UTF-8 但不注明，旧的 Windows 包用 GBK。解压软件猜错了，名字就成了乱码。
// 这里照猜错的编码把乱码变回字节，再用对的编码读一遍。

const utf8 = new TextDecoder('utf-8', { fatal: true });
const loose = new TextDecoder('utf-8');
const strict = (decoder) => (bytes) => {
  try {
    return decoder.decode(bytes);
  } catch {
    return null;
  }
};
const readUtf8 = strict(utf8);
const readGbk = strict(new TextDecoder('gbk', { fatal: true }));

// 字 → 字节。英文 Windows 用 CP437，Node 不带，列在这里；Mac 的「归档实用工具」用 Mac Roman。
const CP437 = 'ÇüéâäàåçêëèïîìÄÅÉæÆôöòûùÿÖÜ¢£¥₧ƒáíóúñÑªº¿⌐¬½¼¡«»░▒▓│┤╡╢╖╕╣║╗╝╜╛┐└┴┬├─┼╞╟╚╔╩╦╠═╬╧╨╤╥╙╘╒╓╫╪┘┌█▄▌▐▀αßΓπΣσµτΦΘΩδ∞φε∩≡±≥≤⌠⌡÷≈°∙·√ⁿ²■\u00a0';
const single = (chars) => new Map([...chars].map((ch, i) => [ch, [i + 128]]));
let tables;
function build() {
  const bytes = Array.from({ length: 128 }, (_, i) => i + 128);
  const gbk = new Map();
  const decoder = new TextDecoder('gbk');
  for (let a = 0x81; a < 0xff; a++) {
    for (let b = 0x40; b < 0xff; b++) if (b !== 0x7f) gbk.set(decoder.decode(Uint8Array.of(a, b)), [a, b]);
  }
  gbk.set('€', [0x80]);
  // 没有对应汉字的位置，Windows 放进自用区（显示成方框），有几处和标准表不同
  for (const [from, code, count] of [[0xa2e3, 0xe76c, 1], [0xa6d9, 0xe78d, 7], [0xa6ec, 0xe794, 2], [0xa6f3, 0xe796, 1], [0xa8bc, 0xe7c7, 1], [0xa8bf, 0xe7c8, 1], [0xa989, 0xe7e7, 13]]) {
    for (let i = 0; i < count; i++) gbk.set(String.fromCharCode(code + i), [(from + i) >> 8, (from + i) & 255]);
  }
  return { gbk, single: [CP437, new TextDecoder('macintosh').decode(Uint8Array.from(bytes))].map(single) };
}
const encode = (text, table) => {
  const out = [];
  for (const ch of text) {
    const code = ch.codePointAt(0);
    const bytes = code < 128 ? [code] : table.get(ch);
    if (!bytes) return null;
    out.push(...bytes);
  }
  return Uint8Array.from(out);
};

// 非英文的字里，常用汉字（GB2312 一级）和中文标点占多少。乱码里多是生僻字，还原对了会明显变多。
function usual(text) {
  const others = [...text].filter((ch) => ch > '\x7f');
  const good = others.filter((ch) => {
    const [a, b] = tables.gbk.get(ch) ?? [];
    return b > 0xa0 && ((a >= 0xb0 && a <= 0xd7) || a === 0xa1 || a === 0xa3);
  });
  return others.length ? good.length / others.length : 1;
}

// 半个字和它后面的一个符号会并成一个记号（? 不能做文件名，解压软件换成 _）。这个字找不回来，留 _；符号若是扩展名的点就补上。
function lossy(name) {
  const bytes = encode(name.replaceAll('\ufffd', '_'), tables.gbk);
  if (!bytes) return null;
  const text = loose.decode(bytes);
  if (!text.includes('\ufffd_') || /\ufffd(?!_)/.test(text) || (text.match(/\p{Script=Han}/gu) ?? []).length < 2) return null; // 只认出一个字的，拿不准
  return text.replace(/\ufffd_(?=(pdf|docx?|xlsx?|pptx?|txt|csv|html?|jpe?g|png|tiff?|bmp|zip|rar)$)/i, '_.').replace(/\ufffd_$/, '_').replaceAll('\ufffd', '_');
}

function fixName(name) {
  if (!/[^\x00-\x7f]/.test(name)) return name;
  try {
    tables ??= build();
  } catch {
    return name; // 这个 Node 不带中文编码
  }
  const flat = name.normalize('NFC');
  const guesses = [];
  const bytes = encode(name, tables.gbk);
  if (bytes) guesses.push(readUtf8(bytes));
  guesses.push(lossy(name));
  for (const table of tables.single) {
    const raw = encode(flat, table);
    if (raw) guesses.push(readUtf8(raw), readGbk(raw));
  }
  const best = guesses.filter((x) => x && !/[\u0000-\u001f\u007f-\u009f\ue000-\uf8ff]/.test(x)).sort((a, b) => usual(b) - usual(a))[0];
  return best && usual(best) >= 0.5 && usual(best) > usual(name) ? best : name;
}
export const fixPath = (path) => path.split('/').map(fixName).join('/');
// 改好以后还缺着字的。
export const isCut = (path) => path.split('/').some((part) => fixName(part) !== part && fixName(part) === lossy(part));

// 一个压缩包里没注明编码的名字，用的是同一种，所以放在一起看。
export function decodeNames(list) {
  const read = list.every((bytes) => readUtf8(bytes) !== null) ? loose : new TextDecoder('gbk');
  return list.map((bytes) => read.decode(bytes));
}
