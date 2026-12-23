<div align="center">

<img src="assets/banner.svg" alt="QuickDoc" width="100%">

<p>
  <a href="https://github.com/hzltt9178/antigravity-quickdoc/releases/latest"><img alt="Release" src="https://img.shields.io/github/v/release/hzltt9178/antigravity-quickdoc?style=flat-square&color=2563EB&label=release"></a>
  <a href="./LICENSE"><img alt="License: MIT" src="https://img.shields.io/github/license/hzltt9178/antigravity-quickdoc?style=flat-square&color=10B981"></a>
  <img alt="Platform" src="https://img.shields.io/badge/platform-Windows%20%7C%20macOS%20%7C%20Linux-475569?style=flat-square">
  <img alt="Antigravity Plugin" src="https://img.shields.io/badge/Antigravity%20Plugin-%E2%89%A5%202.0-2563EB?style=flat-square">
  <a href="https://github.com/biTQ-m/awesome-antigravity-plugins"><img alt="Mentioned in Awesome Antigravity Plugins" src="https://img.shields.io/badge/Awesome-Antigravity%20Plugins-6366f1?style=flat-square&logo=google&logoColor=white"></a>
  <a href="https://github.com/azwosile/agy-market-catalog/blob/main/data/plugins/hzltt9178__antigravity-quickdoc.yml"><img alt="AGY Market 已收录" src="https://img.shields.io/badge/AGY%20Market-%E5%B7%B2%E6%94%B6%E5%BD%95-F59E0B?style=flat-square"></a>
  <img alt="Node.js 20+" src="https://img.shields.io/badge/node-%E2%89%A5%2020-339933?style=flat-square&logo=nodedotjs&logoColor=white">
</p>

<p>
  <b>简体中文</b> · <a href="./README.en.md">English</a> ·
  <a href="https://github.com/hzltt9178/antigravity-quickdoc/releases/latest">下载</a> ·
  <a href="./CHANGELOG.md">更新日志</a> ·
  <a href="https://github.com/hzltt9178/antigravity-quickdoc/issues">反馈问题</a>
</p>

<p>
  <b>Google Antigravity 2.0</b> 右侧辅助面板里的文档查看与编辑插件。<br>
  打开任意项目里的 Word、PPT、Excel、PDF、Markdown、代码和媒体文件，预览、原位修改、保存，选中的内容还能直接发给 AI。
</p>

</div>

## 🧭 目录导航

| 分类 | 内容 |
| :--- | :--- |
| 了解 QuickDoc | [亮点](#features) · [支持格式](#formats) |
| 安装使用 | [环境要求](#requirements) · [安装](#install) · [快捷键](#shortcuts) |
| 维护 | [卸载](#uninstall) · [常见问题](#faq) · [开发](#development) |

<a id="features"></a>

## ✨ 亮点

| | 功能 | 说明 |
| :---: | :--- | :--- |
| 🗂️ | **跨项目读写** | 不限于当前工作区。普通项目和文档目录里的文件都能打开、编辑、`Ctrl+S` 保存。系统目录、Antigravity 内部目录和可执行文件会被拦截。 |
| ✍️ | **预览优先，双击编辑** | 默认只读，避免误触。双击段落、单元格或代码行进入原位编辑，`Esc` 回到预览。 |
| 🧬 | **无损保存** | `.docx` / `.pptx` / `.xlsx` 直接改动 OOXML 里被修改的部分，其余内容（样式、公式、图表等）原样保留。 |
| 📊 | **PPT 页面管理与编辑** | `.pptx` 可新建、复制、删除、上下移动幻灯片，添加文本框、删除段落；文本框、表格、演讲者备注可直接改写。 |
| 🧮 | **表格选区与行列操作** | `.xlsx` / `.csv` / `.tsv` 支持拖选区域、整行整列选择、`Ctrl+C` 复制为 TSV、选区计数 / 求和 / 均值、公式栏编辑；可插入 / 删除行列、按列排序、列头多选筛选；`.xlsx` 还能新建、重命名、删除工作表。 |
| 🖱️ | **拖拽打开与网页 / SVG** | 把文件拖进面板即可打开。HTML 预览保持严格沙箱，支持页内查找和锚点跳转；`.svg` 可旋转、切换背景，并支持预览 / 源码双模式。 |
| 💬 | **引用发给 AI** | 划选文字点「引用」，最多叠加 12 条，输入问题按 `Enter` 直接发到当前主对话；保存后也可一键「发给AI复核?」。 |
| 🔗 | **`Ctrl+Click` 跳转** | 目录、书签、标题锚点、参考文献 `[1]`、单元格、幻灯片页、本地相对路径文档和网页链接都能跳，并支持 `Alt+←` / `Alt+→` 前进后退。 |
| 🔍 | **查找替换** | 所有可编辑格式支持 `Ctrl+H`，可区分大小写、逐项或全部替换；`.docx` 能匹配跨 Word Run 的文本。 |
| 📑 | **大纲与缩略图抽屉** | 左侧常驻把手，展开后显示 Word / Markdown / PDF 大纲或 PPT 幻灯片缩略图，正文向右让位，不遮挡。 |
| 🛟 | **防写坏** | 覆盖 Office 文档前自动备份最近 10 份到插件数据目录，不污染原文件夹；用修改时间做乐观锁；文件被外部改动后约 1 秒内自动刷新。 |
| ↗️ | **系统默认软件打开** | 右上角 `↗` 用 Word / WPS / PowerPoint / Excel / VS Code / Typora 等本机默认软件打开当前文件。`.js` 等脚本类文件会改用编辑器打开，不会被执行。 |
| 🔔 | **更新提示与一键更新** | 启动后及之后每 6 小时检查一次 GitHub Releases 的最新正式版。有新版本时顶栏右侧出现「新版本 vX.Y.Z」，可查看更新日志摘要，并选择「立即安装」「稍后提醒」（24 小时）或「忽略此版本」。安装前校验 SHA-256，失败自动回滚，装完点「立即重启生效」。 |
| 📴 | **离线渲染** | 渲染引擎全部随插件打包，文档内容不会上传。唯一的联网行为是检查更新（只访问 GitHub），离线或网络异常时静默跳过，也可以[关闭](#faq)；外部链接只在你 `Ctrl+Click` 时才会打开。 |

<a id="formats"></a>

## 📄 支持格式

| 类型 | 格式 | 预览 | 编辑 |
| :--- | :--- | :---: | :---: |
| 📝 Word | `.docx` | ✅ | ✅ |
| 📝 Word（旧格式） | `.doc` `.rtf` `.odt` | ✅ | — |
| 📊 演示文稿 | `.pptx` `.ppsx` `.potx` | ✅ | ✅ |
| 📊 演示文稿（旧格式） | `.ppt` `.pps` `.pot` `.odp` | ✅ | — |
| 📈 表格 | `.xlsx` `.csv` `.tsv` | ✅ | ✅ |
| 📈 表格（旧格式） | `.xls` `.ods` | ✅ | — |
| 📕 PDF | `.pdf` | ✅ | — |
| 📘 Markdown | `.md` `.markdown` | ✅（含 KaTeX 公式） | ✅ |
| 🌐 网页与矢量图 | `.html` `.htm` `.svg` | ✅（沙箱） | ✅ 源码 |
| 💻 代码与文本 | `.js` `.ts` `.py` `.go` `.rs` `.java` `.c` `.cpp` `.sh` `.sql` `.json` `.yaml` `.toml` `.xml` `.css` `.txt` `.log` 等 | ✅（高亮） | ✅ |
| 🖼️ 图片 | `.png` `.jpg` `.gif` `.webp` `.ico` 等 | ✅（缩放 / 旋转 / 底色） | — |
| 🎬 音视频 | `.mp4` `.webm` `.mp3` `.wav` `.ogg` `.m4a` | ✅（流式播放） | — |

> [!NOTE]
> 旧格式预览以及 Word / PowerPoint 的「Office 精确视图」依赖 Windows 本机的 Microsoft Office。没有安装时，其余格式的预览和编辑不受影响。

<a id="requirements"></a>

## 📦 环境要求

- **Google Antigravity 2.0** 桌面端
- **Node.js ≥ 20.0.0**（终端运行 `node -v` 确认）
- 可选：Windows 上的 Microsoft Office（Word / PowerPoint），用于 Office 精确视图和旧格式预览

<a id="install"></a>

## 🚀 安装

### 方式一：离线整合包（推荐）

整合包已内置全部 `node_modules`，不需要联网，也不需要 `npm install`。

1. 到 [Releases](https://github.com/hzltt9178/antigravity-quickdoc/releases/latest) 下载 `antigravity-quickdoc-vX.Y.Z-offline.zip`。
2. 解压到 Antigravity 全局插件目录：
   - **Windows**：`%USERPROFILE%\.gemini\config\plugins\`
   - **macOS / Linux**：`~/.gemini/config/plugins/`
3. 确认目录只有一层，不要出现两层同名文件夹：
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
4. 重启 Antigravity，在左侧「插件」页确认 **QuickDoc** 已启用。

### 方式二：从源码安装

安装脚本会把项目复制到插件目录（已有的同名目录会被替换），并在缺少 `node_modules` 时执行 `npm install`，因此需要联网。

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

装完后同样需要重启一次 Antigravity。之后的新版本可以直接在面板里一键更新。

<a id="shortcuts"></a>

## ⌨️ 快捷键

macOS 上把 `Ctrl` 换成 `⌘`。

| 快捷键 | 功能 |
| :--- | :--- |
| 双击正文 / 单元格 / 代码行 | 进入原位编辑 |
| `Ctrl` + 点击 | 跳转目录、锚点、参考文献、单元格、本地文档；网页链接在内置浏览器标签页打开 |
| `Alt` + `←` / `→` | 跳转历史后退 / 前进 |
| `Ctrl` + `S` | 保存（3.5 秒内可点「发给AI复核?」） |
| `Esc` | 退出编辑回到预览，或关闭浮条与抽屉 |
| `Ctrl` + `F` | 页内查找（`Enter` / `Shift+Enter` 上下跳转） |
| `Ctrl` + `H` | 查找替换（可编辑格式自动进入编辑态，`Ctrl+Alt+Enter` 全部替换） |
| `Ctrl` + `O` | 展开 / 收起大纲或缩略图抽屉 |
| `Ctrl` + `P` | 跨项目最近文件切换 |
| `Ctrl` + 滚轮 | 缩放文档 |

<a id="uninstall"></a>

## 🗑️ 卸载

先在 Antigravity「插件」页禁用或卸载 **QuickDoc**，再运行卸载脚本：

- **Windows**：`powershell -ExecutionPolicy Bypass -File .\uninstall.ps1`
- **macOS / Linux**：`./uninstall.sh`

脚本会删除 `~/.gemini/config/plugins/antigravity-quickdoc`，同时清理插件数据目录 `~/.gemini/antigravity/plugin_data/antigravity-quickdoc`（含自动备份）。需要保留备份的话，先自行拷走。

<a id="faq"></a>

## ❓ 常见问题

<details>
<summary><b>保存会不会弄坏原文件的格式？</b></summary>

`.docx` / `.pptx` / `.xlsx` 采用无损写回，只改动实际修改的节点；Excel 里未改动单元格的公式、样式、合并单元格、图表和批注保持原样。保存前还会备份最近 10 份，位置在 `~/.gemini/antigravity/plugin_data/antigravity-quickdoc/backups/`。

</details>

<details>
<summary><b>为什么有些文件打不开？</b></summary>

出于安全考虑，QuickDoc 拒绝打开 Windows 系统目录、Antigravity 内部目录、`~/.gemini/config/` 下的敏感配置（如 `config.json`、`mcp_config.json`）和 `.exe` / `.dll` / `.bat` 等可执行文件。`~/.gemini/config/` 下的 `plugins/`、`skills/`、`rules/`、`workflows/` 目录不受影响。

</details>

<details>
<summary><b>没装 Microsoft Office 能用吗？</b></summary>

能。`.docx` / `.pptx` / `.xlsx` / PDF / Markdown / 代码 / 媒体都由内置的纯 JS 引擎处理。没有 Office 时，只是用不了「Office 精确视图」，以及 `.doc` / `.ppt` 等旧格式的预览。

</details>

<details>
<summary><b>为什么跳转要按 Ctrl，而不是直接点击？</b></summary>

直接点击留给选字和双击编辑，用 `Ctrl`（macOS `⌘`）修饰能避免误触。悬停时会变成手型光标，并提示这是文档自带的「原链接」，还是文本识别出来的「智能匹配」。

</details>

<details>
<summary><b>文件被 AI 或 Office 改了，QuickDoc 会同步吗？</b></summary>

会。外部修改后约 1 秒内自动刷新。如果你在 QuickDoc 里有未保存的改动，保存时的乐观锁会提示冲突，不会静默覆盖。

</details>

<details>
<summary><b>点「↗」没有反应，或者打开的软件不对？</b></summary>

`↗` 使用系统为该后缀设置的默认软件。没有关联时，Windows 会弹出「打开方式」；`.js` 等脚本类文件默认关联到脚本解释器时，会改用编辑器打开，避免误执行。

</details>

<details>
<summary><b>QuickDoc 会联网吗？怎么关掉更新检查？</b></summary>

文档的预览和编辑完全在本机完成。唯一的联网行为是检查和下载新版本，只访问 GitHub（`api.github.com` 及其下载域名）。想关掉自动检查，给 QuickDoc 服务设置环境变量 `QUICKDOC_UPDATE_CHECK=0`，例如写进 `sidecars/viewer/sidecar.json` 的 `env` 字段，然后重启 Antigravity。该文件属于插件本体，升级插件后会被覆盖，需要重新添加。

</details>

<details>
<summary><b>一键更新失败了怎么办？</b></summary>

安装过程出错会自动回滚到旧版本，面板里会显示「更新失败」和原因，点「重试安装」即可。反复失败的话，到 [Releases](https://github.com/hzltt9178/antigravity-quickdoc/releases/latest) 下载离线整合包，按安装方式一手动覆盖。

</details>

<a id="development"></a>

## 🛠️ 开发

```bash
cd sidecars/viewer
npm install
npm test        # 运行冒烟测试和更新模块测试
```

项目结构：

| 路径 | 说明 |
| :--- | :--- |
| `plugin.json` | 插件清单 |
| `sidecars/viewer/server.mjs` | 本地服务（仅监听 `127.0.0.1`） |
| `sidecars/viewer/public/` | 前端界面 |
| `sidecars/viewer/lib/` | Word / PPT / Excel 无损编辑、备份、路径校验、更新检查与安装 |
| `install.*` / `uninstall.*` | 安装与卸载脚本 |

欢迎通过 [Issues](https://github.com/hzltt9178/antigravity-quickdoc/issues) 反馈问题和建议。

## 📝 更新日志与许可

- 版本历史见 [CHANGELOG.md](./CHANGELOG.md)（[English](./CHANGELOG.en.md)）。
- 基于 [MIT License](./LICENSE) 开源。
