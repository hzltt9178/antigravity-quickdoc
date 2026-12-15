# QuickDoc (`antigravity-quickdoc`)

**面向 Google Antigravity 2.0 桌面端的极简跨项目文档查看与编辑侧边栏插件**

QuickDoc 运行在 Antigravity 2.0 右侧辅助面板（`SIDECAR_UI_ENTRYPOINT_AUX_PANE`），专注于两件事：**极致克制的单栏纸面界面** + **彻底打通跨项目本地文档的直接预览与无损原位编辑保存**，纯离线运行、零外部网络请求、零客户端补丁。

---

## 核心特性

* **跨项目自由读写**：不受“当前工作区”限制，支持直接打开、编辑并 `Ctrl+S` 保存任意普通项目与文档目录的文件（自动拦截 Windows 系统目录、Antigravity 内部系统目录及可执行文件）。
* **极简动态顶栏**：36px 单行顶栏，仅按当前文件格式显示必要按钮（无未保存改动时隐藏保存按钮；保存后原地变形 3.5 秒提示 `✓ 已保存 · 发给AI复核?`）。
* **默认预览 + 双入口编辑**：默认预览防误触，可点顶栏切换或**直接双击段落 / 表格单元格 / 代码行**进入原位编辑（`Esc` 退回预览、`Ctrl+S` 保存）。
* **全格式覆盖**：
  * **Word**：`.docx`（高保真排版预览、无损 XML 原位编辑、自动提取中英文大纲、支持调用本机 Microsoft Word 导出精确 PDF 视图）；`.doc` / `.rtf` / `.odt`（只读精确预览）。
  * **演示文稿**：`.pptx` / `.ppsx` / `.potx`（竖向连续幻灯片预览、文本框/表格/演讲者备注原位写回、支持本机 Microsoft PowerPoint 精确 PDF 视图）；`.ppt` / `.pps` / `.pot` / `.odp`（只读精确预览）。
  * **表格**：`.xlsx` / `.csv` / `.tsv`（表格查看与单元格双击编辑，≥2 个工作表自动显示 28px 底部 Sheet 栏）；`.xls` / `.ods`（只读预览）。
  * **PDF / Markdown / HTML / 代码 / 媒体**：`.pdf`（离线 `pdf.js` 懒渲染与划词）、`.md`（排版 + 离线 KaTeX 公式 + 源码编辑）、`.html` / `.svg`（沙箱预览 + 源码编辑）、常见文本/配置/代码（高亮 + 编辑）、图片（缩放/旋转/底色切换）与音视频（Byte-Range 流式播放）。
* **左侧贴边隐藏抽屉**：鼠标靠近文档区左侧边缘自动浮现极细展开按钮，点击向右浮层展开**章节大纲**（Word / Markdown / PDF）或**幻灯片缩略图**（PPT），平时零占宽。
* **全可编辑格式 `Ctrl+H` 查找替换**：支持区分大小写（`Aa`）、逐项替换、全部替换，`.docx` 支持跨 Word Run 文本节点连续匹配与无损替换。
* **全格式 `Ctrl+Click` 智能跳转导航**：按住 `Ctrl`（macOS 为 `⌘`）点击即可跳转目录、文档内书签/标题锚点、学术参考文献 `[1]`、工作表单元格、幻灯片页面、本地相对文档与外部网页链接（在 Antigravity 内优先通过内置浏览器标签页打开）；悬停自动切换手型光标并展示极简提示浮层，清晰区分 **「原链接」** 与 **「智能匹配」**；顶栏支持 `←` / `→`（`Alt+←` / `Alt+→`）历史前进后退。
* **极简底部多段引用栏**：划选任意文档文字浮现「引用」微胶囊，支持单文档/跨文档连续叠加最多 12 条引用，在底部极简悬浮栏输入问题按 `Enter` 直发当前主对话（支持 `Shift+Enter` 换行，保存后「发给AI复核?」亦接入同一交互流）。
* **一键系统默认软件打开 (`↗`)**：右上角支持直接唤起本机默认软件（Word / WPS / PowerPoint / Excel / PDF 阅读器 / VS Code / Typora / 记事本等）打开当前文件，兼容中文路径、空格与特殊字符；自动剥离宿主 Electron 运行环境变量，并拦截 `.js` 等脚本默认执行行为改为安全打开编辑器。
* **防写坏保护 + 热刷新**：覆盖保存 Office 文档前自动留底最近 10 份备份至插件数据目录（不污染原文件夹）；`mtimeMs` 乐观锁防覆盖冲突；外部修改（AI 重生成或本机 Microsoft Office 编辑）1 秒内自动无感刷新。

---

## 环境要求

* **Node.js `>= 20.0.0`**（终端执行 `node -v` 确认）
* **Google Antigravity 2.0 桌面端**
* *可选*：Windows 本机安装 **Microsoft Office（Word / PowerPoint）** 可解锁「Office 精确视图」及 `.doc` / `.ppt` 等旧版格式预览；未安装时其余全部纯 JS 离线引擎照常工作。

---

## 快速安装

### 方式一：离线整合包（推荐，解压即用）

离线整合包已内置全部 `node_modules` 依赖，无需联网或执行 `npm install`。

1. 下载 `antigravity-quickdoc-v1.2.0-offline.zip`。
2. 直接解压覆盖到 Antigravity 全局插件目录：
   * **Windows**：`%USERPROFILE%\.gemini\config\plugins\`
   * **macOS / Linux**：`~/.gemini/config/plugins/`
3. 确认解压后的目录结构为**单层目录**（切勿嵌套两层同名文件夹）：
   ```text
   ~/.gemini/config/plugins/antigravity-quickdoc/
   ├── plugin.json
   ├── assets/
   ├── rules/
   └── sidecars/viewer/
       ├── sidecar.json
       ├── server.mjs
       └── node_modules/
   ```
4. **重启一次 Antigravity**，在左侧「插件」页面确认 **QuickDoc** 已启用即可。

### 方式二：从源码安装（开发者）

**Windows (PowerShell)**
```powershell
git clone https://github.com/hzltt9178/antigravity-quickdoc.git antigravity-quickdoc
cd antigravity-quickdoc
powershell -ExecutionPolicy Bypass -File .\install.ps1
```

**macOS / Linux (Bash)**
```bash
git clone https://github.com/hzltt9178/antigravity-quickdoc.git antigravity-quickdoc
cd antigravity-quickdoc
chmod +x ./install.sh && ./install.sh
```

---

## 常用快捷键

| 快捷键 | 功能 |
| :--- | :--- |
| **双击正文 / 单元格 / 代码行** | 立即进入原位编辑 |
| `Ctrl + 点击`（macOS `⌘ + 点击`） | 跳转目录 / 锚点 / 参考文献 / 单元格 / 本地文档 / 内置浏览器打开网页（防误触） |
| `Alt + ←` / `Alt + →` | 跳转历史后退 / 前进 |
| `Ctrl + S` | 保存当前文档（保存后 3.5 秒内可一键发给 AI 复核） |
| `Esc` | 退出编辑回预览 / 关闭浮条与抽屉 |
| `Ctrl + F` | 页内查找（`Enter` / `Shift+Enter` 跳转） |
| `Ctrl + H` | 查找替换（可编辑格式自动切入编辑态，`Ctrl+Alt+Enter` 全部替换） |
| `Ctrl + O` | 展开 / 收起左侧大纲或幻灯片缩略图抽屉（也支持鼠标移至左边缘点击按钮） |
| `Ctrl + P` | 跨项目最近文件速切弹窗 |
| `Ctrl + 滚轮` | 缩放文档 |

---

## 卸载

先在 Antigravity「插件」页面禁用或卸载 **QuickDoc**，再运行对应卸载脚本（或手动删除 `~/.gemini/config/plugins/antigravity-quickdoc`）：

* **Windows**：`powershell -ExecutionPolicy Bypass -File .\uninstall.ps1`
* **macOS / Linux**：`./uninstall.sh`

---

## 更新日志

详见 [CHANGELOG.md](./CHANGELOG.md)。

---

## License

MIT License — 详见 [LICENSE](./LICENSE)。
