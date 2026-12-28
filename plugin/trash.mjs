// 把一个文件夹放进系统的回收站（Mac 叫废纸篓）。放不进去就报错，绝不改成直接删。
import { spawnSync } from 'node:child_process';
import { existsSync, renameSync } from 'node:fs';
import { basename, join } from 'node:path';

// 网络盘、U 盘没有回收站，Windows 会直接删掉，所以只收本机硬盘上的。
const WINDOWS = `$ErrorActionPreference = 'Stop'
$p = $env:LAWYERBENCH_PATH
$root = [IO.Path]::GetPathRoot($p)
if ($root.StartsWith('\\\\') -or ([IO.DriveInfo]$root).DriveType -ne 'Fixed') { exit 3 }
Add-Type -AssemblyName Microsoft.VisualBasic
[Microsoft.VisualBasic.FileIO.FileSystem]::DeleteDirectory($p, 'OnlyErrorDialogs', 'SendToRecycleBin')`;
const MAC = `ObjC.import('Foundation');
const p = $.NSProcessInfo.processInfo.environment.objectForKey('LAWYERBENCH_PATH');
if (!$.NSFileManager.defaultManager.trashItemAtURLResultingItemURLError($.NSURL.fileURLWithPath(p), $(), $())) throw new Error('trash');`;

export function trash(path) {
  if (process.env.LAWYERBENCH_TRASH) return renameSync(path, join(process.env.LAWYERBENCH_TRASH, basename(path))); // 测试用
  const [command, args] = {
    win32: [join(process.env.SystemRoot ?? 'C:\\Windows', 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe'), ['-NoProfile', '-NonInteractive', '-Command', WINDOWS]],
    darwin: ['/usr/bin/osascript', ['-l', 'JavaScript', '-e', MAC]],
  }[process.platform] ?? [];
  const { status } = command ? spawnSync(command, args, { stdio: 'ignore', windowsHide: true, timeout: 40000, env: { ...process.env, LAWYERBENCH_PATH: path } }) : { status: 3 };
  // 以文件夹还在不在为准
  if (existsSync(path)) throw new Error(status === 3 ? '这个位置没有回收站' : '没能放进回收站');
}
