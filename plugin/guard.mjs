// Codex 打开图片（view_image）前先来问一声：设的是「只用本地」，图又在案件或导入来源的文件夹里，就不许看。
// 只管得住这一个功能，而且要用户在 Codex 里信任过这个钩子才会运行。
import { realpathSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { LOCAL_ONLY, caseFolders, inside, scanMode } from './store.mjs';

const real = (path) => {
  try {
    path = realpathSync.native(path);
  } catch { /* 不存在的照原样比 */ }
  path = path.normalize('NFC');
  return process.platform === 'linux' ? path : path.toLowerCase();
};
const { cwd, tool_input: input } = JSON.parse(readFileSync(0, 'utf8'));
if (scanMode() === '只用本地' && caseFolders().some((dir) => inside(real(resolve(cwd, input.path)), real(dir)))) {
  console.log(JSON.stringify({ hookSpecificOutput: { hookEventName: 'PreToolUse', permissionDecision: 'deny', permissionDecisionReason: LOCAL_ONLY } }));
}
