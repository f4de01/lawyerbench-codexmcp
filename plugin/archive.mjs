// 直接从 .zip 里取文件，不先整个解到硬盘上。包可能很大，所以只读目录和要用的那一段。
import { closeSync, openSync, readSync, statSync, writeFileSync } from 'node:fs';
import * as zlib from 'node:zlib';
import { crc32 as slow } from './docx.mjs';
import { decodeNames, fixPath } from './names.mjs';

export const crc32 = zlib.crc32 ?? slow; // 新的 Node 自带，快得多
const MAX = 1 << 30; // 一次放进内存的上限

function slice(path, start, length) {
  const fd = openSync(path, 'r');
  try {
    const buf = Buffer.alloc(length);
    let got = 0;
    for (let n; got < length && (n = readSync(fd, buf, got, length - got, start + got)) > 0;) got += n;
    if (got < length) throw new Error('压缩包不完整');
    return buf;
  } finally {
    closeSync(fd);
  }
}

function extract(path, { method, packed, size, crc, at }) {
  if (![0, 8].includes(method)) throw new Error('压缩方式不支持，请先解压');
  if (Math.max(packed, size) > MAX) throw new Error('文件太大，请先解压');
  const head = slice(path, at, 30);
  const raw = slice(path, at + 30 + head.readUInt16LE(26) + head.readUInt16LE(28), packed);
  let data;
  try {
    data = method ? zlib.inflateRawSync(raw, { maxOutputLength: Math.max(size, 1) }) : raw;
  } catch { /* 下面一起报 */ }
  if (data?.length !== size || crc32(data) !== crc) throw new Error('在压缩包里已损坏');
  return data;
}

// 回包里的文件：{ name, size, crc, read(), write(写到哪) }。name 用 / 分隔，乱码已改好，也去掉了 .. 这类往外跳的。
// strict 是别人给的流程包：名称原样给；有往外跳的、快捷链接，整个不收。
export function openZip(path, strict) {
  const { size: total } = statSync(path);
  const tail = slice(path, Math.max(0, total - 65557), Math.min(total, 65557));
  let end = tail.length - 22;
  while (end >= 0 && tail.readUInt32LE(end) !== 0x06054b50) end--;
  if (end < 0) throw new Error(`压缩包打不开，可能没下载完：${path}`);
  const [count, length, start] = [tail.readUInt16LE(end + 10), tail.readUInt32LE(end + 12), tail.readUInt32LE(end + 16)];
  if (count === 0xffff || start === 0xffffffff) throw new Error(`压缩包太大，请先解压，再给文件夹：${path}`);
  const index = slice(path, start, length);
  const files = [];
  for (let i = 0, at = 0; i < count; i++) {
    if (at + 46 > length || index.readUInt32LE(at) !== 0x02014b50) throw new Error(`压缩包已损坏：${path}`);
    const [flags, method] = [index.readUInt16LE(at + 8), index.readUInt16LE(at + 10)];
    const [crc, packed, size] = [16, 20, 24].map((x) => index.readUInt32LE(at + x));
    const [name, extra, note] = [28, 30, 32].map((x) => index.readUInt16LE(at + x));
    const link = index.readUInt32LE(at + 38) >>> 28 === 0xa; // Mac 的快捷链接
    files.push({ bytes: index.subarray(at + 46, at + 46 + name), marked: !!(flags & 0x800), locked: !!(flags & 1), link, method, crc, packed, size, at: index.readUInt32LE(at + 42) });
    at += 46 + name + extra + note;
  }
  const unmarked = files.filter((f) => !f.marked);
  decodeNames(unmarked.map((f) => f.bytes)).forEach((name, i) => { unmarked[i].name = name; });
  const rawOf = (f) => f.name ?? f.bytes.toString('utf8');
  if (strict && files.some((f) => f.link)) throw new Error('里面有快捷方式');
  const odd = strict && files.find((f) => /[\\:\0]|^\/|(^|\/)\.{1,2}(\/|$)/.test(rawOf(f)));
  if (odd) throw new Error(`里面有往外写的路径「${rawOf(odd)}」`);
  return files.flatMap((f) => {
    const name = (strict ? rawOf(f) : fixPath(rawOf(f).replaceAll('\\', '/'))).split('/').filter((part) => !['', '.', '..'].includes(part)).join('/');
    if (!name || f.link || /[\\/]$/.test(rawOf(f))) return [];
    if (f.locked) throw new Error(`压缩包加了密码，请先解压：${path}`);
    return [{ name, size: f.size, crc: f.crc, read: () => extract(path, f), write: (to) => writeFileSync(to, extract(path, f)) }];
  });
}
