# 律师工作台

装在 Codex 桌面端里的办案插件。把案件材料交给它，点「下一步」，它照空白模板写出一份 Word：查得到依据的填好，没把握的标黄留给你。自带破产清算和强制清算两套流程。

<img src="images/case.png" width="420" alt="案件面板：进度、要你定的事、每份文书的状态">

当前版本 0.4.8，试用版。第一次用，请先看[使用手册](使用手册.md)，约十分钟。

## 安装

- **Mac**：需要 macOS 13 以上，不用另装别的。
- **Windows**：先装好 [Node.js](https://nodejs.org) 的 LTS 版（下载 `.msi`，双击一路下一步），然后完全退出并重开 Codex。
- 两边都请先装好 Microsoft Word 或 WPS。

在 Codex 里新建一个对话，把下面整段复制进去发出，Mac 和 Windows 都用这一段。它要运行命令时会请你同意。

```text
请帮我安装 Codex 插件「律师工作台」，来源是 GitHub 公开仓库 https://github.com/f4de01/lawyerbench-codexmcp 。按顺序做，需要我点同意或自己操作时停下来，用一两句话告诉我怎么做：

1. 看这台电脑是 Mac 还是 Windows。下面的「分支」，Mac 用 mac，Windows 用 main。Mac 上找不到 codex 命令时，用应用自带的 /Applications/ChatGPT.app/Contents/Resources/codex-cli/bin/codex（应用名也可能是 Codex.app），不要另外安装。

2. 只有 Windows 要做这一步：用 where.exe node 和 node -v 查有没有另外安装的 Node.js，要 18 以上，Codex 自带的那份不算。没有的话，请我到 https://nodejs.org 下载 LTS 版安装包，装好后完全退出并重开 Codex，再把这段话发一次，然后停下。

3. 查有没有 git。Mac 用 xcode-select -p 查，报错就当作没有，不要直接运行 git，免得弹出安装窗口。Windows 用 git --version 查。

4. 有 git 的，运行（最后换成分支名）：
codex plugin marketplace add f4de01/lawyerbench-codexmcp@分支
没有 git 的，不用装。下载 https://github.com/f4de01/lawyerbench-codexmcp/archive/refs/heads/分支.zip ，解压（Mac 用 ditto -xk），把里面那个文件夹放到我的用户目录，改名为 lawyerbench-plugin，再用它的完整路径运行：
codex plugin marketplace add "完整路径"

5. 运行 codex plugin add lawyerbench@lawyerbench

6. 运行 codex plugin list，确认 lawyerbench@lawyerbench 显示 installed, enabled，把版本号告诉我。

如果提示 lawyerbench 已经从别的来源添加过，先问我，我同意后运行 codex plugin remove lawyerbench@lawyerbench 和 codex plugin marketplace remove lawyerbench，再从第 4 步做。不要动我的案件文件夹，也不要动用户目录里的 .lawyerbench 文件夹。

不要替我信任钩子，也不要改 Codex 的其他设置。做完后提醒我：完全退出 Codex 再打开，到「设置 → 钩子」信任「律师工作台」那一条，然后新建对话。哪一步出错，把命令和完整的报错原样贴出来，不要自己换别的办法。
```

做完后：

1. 完全退出 Codex（Mac 按 `Command + Q`，Windows 用菜单「文件 → 退出」），再打开。
2. 到「设置 → 钩子」（Settings > Hooks），信任「律师工作台」那一条。[它是什么、为什么要信任](使用手册.md#三信任钩子)
3. 新建一个对话，发一句「用律师工作台看进度」。右边出现面板，就装好了。没出现，看[装不上时](使用手册.md#十三装不上时)。

## 更新

把下面整段发给 Codex，做完后同样退出重开，**并再信任一次钩子**。

```text
请把 Codex 插件「律师工作台」更新到最新版。先运行 codex plugin list 记下现在的版本号，再运行 codex plugin marketplace upgrade lawyerbench。

如果提示它不是 Git 来源，说明当初是下载 ZIP 装的：重新下载 ZIP（Mac 是 https://github.com/f4de01/lawyerbench-codexmcp/archive/refs/heads/mac.zip ，Windows 是 https://github.com/f4de01/lawyerbench-codexmcp/archive/refs/heads/main.zip ），用里面的内容替换我用户目录里的 lawyerbench-plugin 文件夹，再运行 codex plugin add lawyerbench@lawyerbench。

最后运行 codex plugin list，告诉我更新前后的版本号。不要动我的案件文件夹和用户目录里的 .lawyerbench 文件夹，也不要替我信任钩子。做完后提醒我：完全退出 Codex 再打开，到「设置 → 钩子」重新信任「律师工作台」那一条。
```

## 用之前要知道

- **材料会交给 Codex 的模型处理。** 换成「只用本地」能减少图片外传，但文字仍会交给模型，图片也不能保证完全拦住。不能外传的材料，请不要导入。
- **写出的文书必须由律师核对后再用。** 没有标黄，不等于一定正确。
- 只在 Windows 的 Codex 桌面端上用虚构案件完整试过。Mac 真机、Claude 桌面端、真实的扫描件还没有验证。

## 许可

可以免费下载、安装，用来办案；不可以转发、改了再发布或出售，见 [LICENSE](LICENSE)。第三方组件、法院和律所的模板各有来源，见[第三方与来源说明](第三方与来源说明.md)。

遇到问题请提 Issue，截图带上面板最下面那行版本号。**Issue 是公开的，不要贴真实案件的内容、文件或截图。**
