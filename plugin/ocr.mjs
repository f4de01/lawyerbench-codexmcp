// 本地文字识别：RapidOCR 用的 PP-OCRv6 模型，经 onnxruntime 的 WebAssembly 版在 Node 里跑，图片不出本机。
// 识别一页要几秒，放在单独的线程里（ocr/worker.mjs），面板和别的工具不用等它。
import { Worker } from 'node:worker_threads';

let worker;
let idle;
let seq = 0;
const waiting = new Map();
const settle = (error) => {
  for (const { reject } of waiting.values()) reject(error);
  waiting.clear();
  worker = null;
};
// 给一张灰度图 { data, width, height, turn }（turn 是要顺时针转的度数），回按阅读顺序排好的行：[[[字, 把握], …], …]。
export function recognize(img) {
  if (!worker) {
    const w = worker = new Worker(new URL('./ocr/worker.mjs', import.meta.url), { stdout: true }); // 标准输出是协议专用的
    w.on('message', ({ id, lines, error }) => {
      const { resolve, reject } = waiting.get(id);
      waiting.delete(id);
      if (!waiting.size) {
        w.unref();
        idle = setTimeout(() => { worker = null; w.terminate(); }, 60000).unref(); // 模型占几百 MB 内存，闲一分钟就放掉
      }
      if (error) reject(new Error(error));
      else resolve(lines);
    });
    w.on('error', (e) => { if (worker === w) settle(e); });
    w.on('exit', () => { if (worker === w) settle(new Error('识别中断了')); });
  }
  clearTimeout(idle);
  worker.ref();
  return new Promise((resolve, reject) => {
    waiting.set(++seq, { resolve, reject });
    worker.postMessage({ id: seq, img });
  });
}
