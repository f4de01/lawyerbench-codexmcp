// 识别线程：找出每一行字，摆正，逐行识别，再照阅读顺序排好。做法照 RapidOCR。
import { readFileSync } from 'node:fs';
import { cpus } from 'node:os';
import { parentPort } from 'node:worker_threads';

const local = (name) => new URL(`./${name}`, import.meta.url);

let engine;
async function load() {
  const ort = await import('./ort.mjs');
  ort.env.wasm.numThreads = Math.min(4, Math.max(1, cpus().length - 1));
  ort.env.logLevel = 'error';
  const open = (name) => ort.InferenceSession.create(readFileSync(local(name)));
  const [det, rec] = [await open('PP-OCRv6_det_small.onnx'), await open('PP-OCRv6_rec_small.onnx')];
  const chars = ['', ...readFileSync(local('chars.txt'), 'utf8').split(/\r?\n/), ' '];
  const run = async (session, { data, width, height }) => {
    const n = width * height;
    const input = new Float32Array(n * 3);
    for (let i = 0; i < n; i++) input[i] = input[i + n] = input[i + 2 * n] = data[i] / 127.5 - 1;
    const out = await session.run({ [session.inputNames[0]]: new ort.Tensor('float32', input, [1, 3, height, width]) });
    return out[session.outputNames[0]];
  };
  return { det: (img) => run(det, img), rec: (img) => run(rec, img), chars };
}

// 把原图里的一个四边形（左上、右上、右下、左下）摆正成 w×h。缩小时多取几点平均，免得噪点变成笔画。
function warp({ data, width, height }, [a, b, c, d], w, h, padded = w) {
  const out = new Uint8Array(padded * h).fill(128); // 右边补的空白在模型眼里是 0
  const nx = Math.max(1, Math.round(Math.hypot(b[0] - a[0], b[1] - a[1]) / w));
  const ny = Math.max(1, Math.round(Math.hypot(d[0] - a[0], d[1] - a[1]) / h));
  const clamp = (v, max) => (v < 0 ? 0 : v > max ? max : v);
  for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) {
    let sum = 0;
    for (let j = 0; j < ny; j++) for (let i = 0; i < nx; i++) {
      const [u, v] = [(x + (i + 0.5) / nx) / w, (y + (j + 0.5) / ny) / h];
      const at = (k) => (a[k] * (1 - u) + b[k] * u) * (1 - v) + (d[k] * (1 - u) + c[k] * u) * v;
      const [px, py] = [clamp(at(0) - 0.5, width - 1), clamp(at(1) - 0.5, height - 1)];
      const [x0, y0] = [Math.floor(px), Math.floor(py)];
      const [x1, y1] = [Math.min(x0 + 1, width - 1), Math.min(y0 + 1, height - 1)];
      const [fx, fy] = [px - x0, py - y0];
      sum += (data[y0 * width + x0] * (1 - fx) + data[y0 * width + x1] * fx) * (1 - fy) + (data[y1 * width + x0] * (1 - fx) + data[y1 * width + x1] * fx) * fy;
    }
    out[y * padded + x] = sum / (nx * ny);
  }
  return { data: out, width: padded, height: h };
}

// 围住这些点的最小矩形：中心、长边方向、长、宽。
function tightBox(points) {
  points.sort((p, q) => p[0] - q[0] || p[1] - q[1]);
  const half = (list) => {
    const hull = [];
    for (const p of list) {
      while (hull.length > 1 && (hull.at(-1)[0] - hull.at(-2)[0]) * (p[1] - hull.at(-2)[1]) <= (hull.at(-1)[1] - hull.at(-2)[1]) * (p[0] - hull.at(-2)[0])) hull.pop();
      hull.push(p);
    }
    return hull.slice(0, -1);
  };
  const hull = [...half(points), ...half([...points].reverse())];
  let best;
  hull.forEach((p, i) => {
    const q = hull[(i + 1) % hull.length];
    const size = Math.hypot(q[0] - p[0], q[1] - p[1]);
    const [ux, uy] = [(q[0] - p[0]) / size, (q[1] - p[1]) / size];
    const us = hull.map(([x, y]) => x * ux + y * uy);
    const vs = hull.map(([x, y]) => y * ux - x * uy);
    const [u0, u1, v0, v1] = [Math.min(...us), Math.max(...us), Math.min(...vs), Math.max(...vs)];
    const area = (u1 - u0) * (v1 - v0);
    if (!best || area < best.area) best = { area, ux, uy, w: u1 - u0, h: v1 - v0, u: (u0 + u1) / 2, v: (v0 + v1) / 2 };
  });
  if (!best) return null;
  let { ux, uy, w, h } = best;
  const [x, y] = [best.u * ux - best.v * uy, best.u * uy + best.v * ux];
  if (Math.abs(uy) > Math.abs(ux)) [ux, uy, w, h] = [-uy, ux, h, w]; // 取接近水平的那条边
  if (ux < 0) [ux, uy] = [-ux, -uy];
  return { x, y, ux, uy, w, h };
}

// 找出图上每一行字的位置。
async function detect(img, det) {
  const long = Math.max(img.width, img.height);
  const short = Math.min(img.width, img.height);
  const scale = Math.min(2000 / long, Math.max(1, 736 / short));
  const [width, height] = [img.width, img.height].map((x) => Math.max(32, Math.round((x * scale) / 32) * 32));
  const [kx, ky] = [img.width / width, img.height / height];
  const { data } = await det(warp(img, [[0, 0], [img.width, 0], [img.width, img.height], [0, img.height]], width, height));
  const seen = new Uint8Array(width * height);
  const boxes = [];
  for (let start = 0; start < data.length; start++) {
    if (seen[start] || data[start] <= 0.3) continue;
    seen[start] = 1;
    const spot = [start];
    let sum = 0;
    for (let i = 0; i < spot.length; i++) {
      const [x, y] = [spot[i] % width, Math.floor(spot[i] / width)];
      sum += data[spot[i]];
      for (let b = Math.max(0, y - 1); b <= Math.min(height - 1, y + 1); b++) for (let a = Math.max(0, x - 1); a <= Math.min(width - 1, x + 1); a++) {
        const n = b * width + a;
        if (!seen[n] && data[n] > 0.3) {
          seen[n] = 1;
          spot.push(n);
        }
      }
    }
    const box = sum / spot.length > 0.5 && tightBox(spot.flatMap((i) => {
      const [x, y] = [i % width, Math.floor(i / width)];
      return [[x, y], [x + 1, y], [x, y + 1], [x + 1, y + 1]];
    }));
    if (!box || Math.min(box.w, box.h) < 3) continue;
    const grow = (box.w * box.h * 1.6) / (box.w + box.h); // 模型给的是缩过的字块，照训练时的比例放回去
    const { x, y, ux, uy } = box;
    const [w, h] = [box.w + grow, box.h + grow];
    const corner = (i, j) => [(x + (i * w * ux - j * h * uy) / 2) * kx, (y + (i * w * uy + j * h * ux) / 2) * ky];
    boxes.push({ quad: [corner(-1, -1), corner(1, -1), corner(1, 1), corner(-1, 1)], x: x * kx, y: y * ky, w: w * kx, h: h * ky, slope: (uy * ky) / (ux * kx) });
  }
  return boxes;
}

async function readBox(img, { quad, w, h }, { rec, chars }) {
  if (h >= w * 1.5) { // 竖着的一条，转过来读
    quad = [quad[1], quad[2], quad[3], quad[0]];
    [w, h] = [h, w];
  }
  const width = Math.max(8, Math.ceil((48 * w) / h));
  const { data, dims: [, steps, classes] } = await rec(warp(img, quad, width, 48, Math.max(320, width)));
  const text = [];
  let last = 0;
  for (let t = 0; t < steps; t++) {
    let best = 0;
    for (let k = 1; k < classes; k++) if (data[t * classes + k] > data[t * classes + best]) best = k;
    const sure = data[t * classes + best];
    if (best && best === last) text.at(-1)[1] = Math.max(text.at(-1)[1], sure);
    else if (best) text.push([chars[best], sure]);
    last = best;
  }
  return text;
}

const middle = (list) => [...list].sort((a, b) => a - b)[list.length >> 1];
const mean = (list) => list.reduce((s, x) => s + x, 0) / (list.length || 1);

// 照阅读顺序排：先按整页的倾斜摆平，高低差不到半行的算同一行，从左到右。
function inOrder(boxes) {
  const slope = middle(boxes.filter((b) => b.w > b.h * 3).map((b) => b.slope)) ?? 0;
  const rows = [];
  for (const b of boxes.map((x) => ({ ...x, level: x.y - x.x * slope })).sort((a, z) => a.level - z.level)) {
    const row = rows.at(-1);
    if (row && b.level - row.at(-1).level < Math.min(b.h, row.at(-1).h) / 2) row.push(b);
    else rows.push([b]);
  }
  return rows.map((row) => row.sort((a, z) => a.x - z.x).flatMap((b, i) => {
    if (!i) return b.text;
    const a = row[i - 1];
    const near = b.x - b.w / 2 - a.x - a.w / 2 < b.h * 1.5;
    const lost = near && /\d/.test(a.text.at(-1)[0]) && /\d/.test(b.text[0][0]); // 一串数字中间断开，多半有糊掉没认出的
    return [...(lost ? [['？', 0]] : [[' ', 1], [' ', 1]]), ...b.text];
  }));
}

const turned = ({ data, width, height }) => { // 顺时针转 90 度
  const out = new Uint8Array(data.length);
  for (let y = 0; y < height; y++) for (let x = 0; x < width; x++) out[x * height + height - 1 - y] = data[y * width + x];
  return { data: out, width: height, height: width };
};

async function readPage({ turn = 0, ...img }) {
  engine ??= load();
  const e = await engine;
  for (let i = 0; i < turn; i += 90) img = turned(img);
  let boxes = await detect(img, e.det);
  if (boxes.filter((b) => b.h > b.w * 1.5).length * 2 > boxes.length) { // 字多半是竖着的条：整页横放了
    img = turned(img);
    boxes = await detect(img, e.det);
  }
  const read = async (page, list) => {
    for (const b of list) b.text = await readBox(page, b, e);
    const found = list.filter((b) => b.text.length && mean(b.text.map((c) => c[1])) > 0.5);
    return { found, sure: mean(found.flatMap((b) => b.text.map((c) => c[1]))) };
  };
  let best = await read(img, boxes);
  if (boxes.length && best.sure < 0.8) { // 多半是倒着的，转半圈再试
    const flipped = turned(turned(img));
    const again = await read(flipped, await detect(flipped, e.det));
    if (again.sure > best.sure) best = again;
  }
  return inOrder(best.found);
}

parentPort.on('message', async ({ id, img }) => {
  try {
    parentPort.postMessage({ id, lines: await readPage(img) });
  } catch (e) {
    parentPort.postMessage({ id, error: e.message });
  }
});
