# 律师工作台

装在 Codex 桌面端里的办案插件。把案件材料交给它，点「下一步」，它照空白模板写出一份 Word：查得到依据的填好，没把握的标黄留给你。自带破产清算和强制清算两套流程。

<img src="images/case.png" width="420" alt="案件面板：进度、要你定的事、每份文书的状态">

当前版本 0.4.15，试用版。第一次用，请先看[使用手册](使用手册.md)，几分钟就能看完。

## 安装

在 Codex 里新建一个对话，复制这句话发出去，Mac 和 Windows 都一样：

```text
请打开 https://raw.githubusercontent.com/f4de01/lawyerbench-codexmcp/main/AGENT-SETUP.md ，照「安装」一节，帮我装好 Codex 插件「律师工作台」。需要我点的地方，停下来告诉我怎么点。
```

装好后还有三件事要你自己点：完全退出再打开 Codex、信任钩子、把它固定在右侧栏。照[使用手册](使用手册.md)看图做。

- Mac 要 macOS 13 以上，不用另装别的。Windows 要有 [Node.js](https://nodejs.org)，没有的话 Codex 会告诉你怎么装。
- 两边都请先装好 Microsoft Word 或 WPS。
- 安装、更新、排错和全部配置的细节，写在给 Codex 看的 [AGENT-SETUP.md](AGENT-SETUP.md)。

## 更新

有新版时发这一句，做完后同样完全退出再打开，**并再信任一次钩子**：

```text
请打开 https://raw.githubusercontent.com/f4de01/lawyerbench-codexmcp/main/AGENT-SETUP.md ，照「更新」一节，把 Codex 插件「律师工作台」更新到最新版。做完告诉我版本号、这次改了什么，还有要我自己点的地方（重新信任钩子、旧文书怎样用上新规则）。
```

## 用之前要知道

- **材料会交给 Codex 的模型处理。** 换成「只用本地」能减少图片外传，但文字仍会交给模型，图片也不能保证完全拦住。不能外传的材料，请不要导入。
- **写出的文书必须由律师核对后再用。** 没有标黄，不等于一定正确。
- 只在 Windows 的 Codex 桌面端上用虚构案件完整试过。Mac 真机、Claude 桌面端、真实的扫描件还没有验证。

## 许可

可以免费下载、安装，用来办案；不可以转发、改了再发布或出售，见 [LICENSE](LICENSE)。第三方组件、法院和律所的模板各有来源，见[第三方与来源说明](第三方与来源说明.md)。

遇到问题请提 Issue，截图带上面板最下面那行版本号。**Issue 是公开的，不要贴真实案件的内容、文件或截图。**
