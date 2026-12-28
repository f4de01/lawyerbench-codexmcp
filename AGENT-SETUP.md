# 律师工作台：给 agent 的配置说明

这是使用手册的第二部分，写给在用户电脑上运行的 Codex。用户是律师，多半不懂命令行。用户让你安装、更新、卸载或排错时，照对应的一节做。第一部分是给律师看的[使用手册](使用手册.md)。

适用版本 0.4.9。

## 做事的规矩

- 按顺序做。需要用户点同意或自己操作时停下来，用一两句中文说清楚点哪里。
- 不要替用户信任钩子，不要改 Codex 的其他设置。
- 不要动案件文件夹（默认在用户目录的 `律师工作台/`），也不要动用户目录的 `.lawyerbench/`。
- 哪一步出错，把命令和完整报错原样告诉用户，除了这里写明的处理办法，不要自己换别的办法。

## 只能由用户本人做的

做完安装或更新，把这几件告诉用户：

1. 完全退出 Codex 再打开。Mac 按 `Command + Q`，Windows 用菜单「文件 → 退出」。
2. 到「设置 → 钩子」（Settings > Hooks），点「律师工作台」，看过后点「信任」。每次更新后都要再信任一次。
3. 新建对话，发「用律师工作台看进度」。右边出现面板就好了，最下面一行小字是版本号。
4. 把它固定在右侧栏：点窗口右上角「显示标签页」，点「打开」那一行的「…」，把指针放到「律师工作台」上，点它右边的图钉。

## 安装

**1. 看系统，定分支。** Mac 用 `mac`，Windows 用 `main`。两个分支只有启动方式不同。Mac 要 macOS 13 以上。

**2. 找 codex 命令。** Mac 上找不到时，用应用自带的 `/Applications/ChatGPT.app/Contents/Resources/codex-cli/bin/codex`（应用名也可能是 `Codex.app`），不要另外安装。

**3. 只有 Windows：查 Node.js。** 运行 `where.exe node` 和 `node -v`，要另外安装的、18 以上，Codex 自带的那份不算。没有的话，请用户到 <https://nodejs.org> 下载 LTS 版 `.msi`，双击一路下一步，完全退出并重开 Codex，再把原来那句话发一次。然后停下。Mac 不用装，插件会用 Codex 自带的那份。

**4. 查 git。** Mac 用 `xcode-select -p` 查，报错就当作没有，不要直接运行 `git`，免得弹出安装窗口。Windows 用 `git --version` 查。

**5. 添加来源。**

有 git 的，把「分支」换成 `mac` 或 `main`：

```text
codex plugin marketplace add f4de01/lawyerbench-codexmcp@分支
```

没有 git 的，不用装。下载 `https://github.com/f4de01/lawyerbench-codexmcp/archive/refs/heads/分支.zip`，解压（Mac 用 `ditto -xk`），把里面那个文件夹放到用户目录，改名为 `lawyerbench-plugin`，再用它的完整路径运行：

```text
codex plugin marketplace add "完整路径"
```

提示 `lawyerbench` 已经从别的来源添加过时，先问用户，同意后照「卸载」做一遍，再重做这一步。

**6. 安装并确认。**

```text
codex plugin add lawyerbench@lawyerbench
codex plugin list
```

看到 `lawyerbench@lawyerbench` 是 `installed, enabled` 才算装上。把版本号告诉用户，再说「只能由用户本人做的」那几件。

## 更新

```text
codex plugin list
codex plugin marketplace upgrade lawyerbench
codex plugin list
```

第一次和最后一次是为了记下更新前后的版本号，都告诉用户。

提示它不是 Git 来源（not configured as a Git marketplace），说明当初是下载 ZIP 装的：照「安装」第 5 步重新下载 ZIP，用里面的内容替换用户目录里的 `lawyerbench-plugin`，再运行 `codex plugin add lawyerbench@lawyerbench`。

Windows 上报「文件被占用」时，照「卸载」一节里写的办法处理。

做完提醒用户：完全退出再打开，**重新信任钩子**。

### 各版本的变化

- **0.4.9**：能接手做到一半的案件。先选好节点图才能认，认出的每份都要律师确认。更新后不要退回 0.4.8，否则确认过的 PDF 会显示成未出（文件还在）。
- **0.4.8**：第一个公开版。

## 卸载

```text
codex plugin remove lawyerbench@lawyerbench
codex plugin marketplace remove lawyerbench
```

Windows 上报「文件被占用」（错误 32），是插件的后台进程还开着。先请用户完全退出 Codex 再打开，不要打开面板，再把同一条命令运行一次。还不行，问过用户后，停掉占着文件的进程再试：它们是 `node.exe ./server.mjs`，命令行里看不出是谁的，要看进程的工作目录，只停在 `.codex\plugins\cache\lawyerbench` 下面的，别的 `node` 进程不要动。

案件都会留着。

## 检查和排错

只查看，不修改。依次运行，把完整输出给用户看，里面的用户名换成 XXX：

1. 系统版本和芯片类型。
2. Node.js：Mac 运行 `/bin/zsh -lc 'which node; node -v'`，Windows 运行 `where.exe node` 和 `node -v`。
3. `codex --version`、`codex plugin list`、`codex mcp list`。
4. 调用律师工作台的 `progress` 工具。

| 情况 | 多半是 | 怎么办 |
| --- | --- | --- |
| 列表里没有插件 | 没装上 | 照「安装」做 |
| 已安装，但没有 `progress` 工具 | 没有完全退出重开；Windows 没装 Node.js | 请用户重开；Windows 装 Node.js |
| Mac 已重开，仍没有工具 | 没找到 Codex 自带的 Node.js | 请用户到 <https://nodejs.org> 装 LTS 版 `.pkg`，再重开 |
| 下载失败 | 打不开 GitHub | 请用户用浏览器打开 <https://github.com/f4de01/lawyerbench-codexmcp> 试试；可在别的电脑下载 ZIP 拷过来 |
| 面板是空白的 | Codex 的[已知问题](https://github.com/openai/codex/issues/44370) | 请用户拖一下对话和侧栏之间的分隔线 |
| 点「下一步」没动静 | 话已填进输入框，没有发出 | 请用户点发送键 |
| 点答案后没有改 | 那份 Word 还开着 | 请用户关掉再点 |
| Mac 打开的不是 Word | 默认程序不对 | 请用户选中一个 `.docx`，按 `Command + I`，「打开方式」选 Word，点「全部更改」 |
| Mac 读不到文件夹 | 没有允许访问 | 「系统设置 → 隐私与安全性 → 文件与文件夹」，给 Codex 或 ChatGPT 打开 |
| 导入后少了文件，或名字有 `_` | 先解压过 | 请用户直接导入原来的 `.zip` |
| 有文件读不出 | `.doc`、`.xls`、`.rar`、`.7z`、加密的压缩包读不了 | 另存为 `.docx`、`.xlsx`；用别的软件先解压 |

## 配置一览

装好后自动配好，不需要 API 密钥，也不用改 Codex 的配置文件或个性化设置。

| 项目 | 内容 |
| --- | --- |
| 来源 | 名称 `lawyerbench`，指向 `f4de01/lawyerbench-codexmcp`，Mac 用 `mac` 分支，Windows 用 `main` 分支 |
| 插件 | `lawyerbench@lawyerbench` |
| MCP 服务 | Mac 是 `./start server.mjs`，Windows 是 `node ./server.mjs`。在用户电脑上运行，没有另外的服务器 |
| 技能 | `next-document`，写一份文书的做法 |
| 钩子 | 见下表 |

### 钩子

只有一条。内容对不上，或多出别的，请用户不要信任。

| 项目 | 应该是 |
| --- | --- |
| 触发时机 | `PreToolUse` |
| 匹配 | `^view_image$` |
| 命令 | Mac 是 `"…/start" guard.mjs`，Windows 是 `node "…/guard.mjs"` |
| 超时 | 10 秒 |

它在 Codex 打开图片前运行 [`plugin/guard.mjs`](plugin/guard.mjs)。图片在案件文件夹、或导入过的文件夹里，而且扫描件设成了「只用本地」，就不让看。不联网，不改文件，不读图片内容。不信任它，其他功能照常，只是少了这道拦截。

它不是完整的边界。拦不住的有：没有信任钩子；用户自己把图拖进对话；用命令把图转存到别处再看；换读法以前已经看过的图；单独选文件导入时，原来位置上的图。不要对用户说图片一定不会离开电脑。

### 扫描件的读法

在面板「材料 → 扫描件」里换，对这台电脑上的全部案件有效，换了以后请用户新建对话。

| 读法 | 图片交给模型吗 |
| --- | --- |
| 模型看图（默认） | 都交，认得最准，额度用得多 |
| 本地优先 | 只交本机认不清的几页，面板会列出 |
| 只用本地 | 工作台不交，认不清的标黄 |

三种读法都会把文字交给模型。

### 文件放在哪

| 位置 | 里面是什么 |
| --- | --- |
| 用户目录的 `律师工作台/案件名/` | 一个案件的全部内容，备份和搬走都以它为单位 |
| 其中的 `材料/`、`模板/`、`指引/`、`待分类/` | 导入的文件 |
| 其中的 `文书/` | 写好的 Word；`文书/旧版/` 是每次重出前的上一版 |
| 其中的 `案件.json`、`.写出/`、`.识别/` | 进度、出处和识别结果，不要手动改 |
| 用户目录的 `.lawyerbench/` | 案件列表、扫描件的读法、存下的节点图 |

案件文件夹搬走后，用户说「把某某文件夹（完整路径）里的案件加回来」就行。

### 接手做到一半的案件

选好节点图、分类时，把以前写好的文书对到节点上，律师在面板确认后才算完成。确认时复制一份进 `文书/`，原来的文件不动。

- Word 里还空着或标黄的，确认后算「标黄」，填好去黄才算完成。PDF 和照片能算完成、能打开、能引用，不能改。
- 在别处办好、没有文件的：点齿轮「编辑节点」，点那份的「已办好」。
- 还没确认时点「下一步」，面板会先请律师确认，不会往对话里发话。

## 还没验证的

- 只在 Windows 的 Codex 桌面端上，用虚构案件完整试过。
- Mac：自动测试通过，在 GitHub 的 Mac 机器（苹果芯片和 Intel）上用命令装通、起得来，没有人在界面上用过。
- Claude 桌面端没有试过，不提供安装方法。
- 真实的扫描件没有试过，盖章遮住的字、复杂的表格可能认不准。
- 接手做到一半的案件：靠模型看内容，把旧文书对到节点上，可能认错，所以每份都要律师确认。
