# Changelog

**简体中文** · [English](./CHANGELOG.en.md)

本项目遵循 [Semantic Versioning](https://semver.org/) 语义化版本规范。

## [1.3.1] - 2026-12-21

### Added
- **新版本更新提示与一键安装**：
  - Sidecar 服务端自动检查 GitHub Releases 最新正式 SemVer 版本（启动后异步检测 + 每 6 小时静默缓存，忽略 draft/pre-release，离线与网络异常完全静默不阻塞主功能）。
  - 在 QuickDoc 面板顶栏右侧提供克制的更新提示胶囊（小圆点 + `新版本 vX.Y.Z`），支持展开查看更新日志摘要、「立即安装」、「稍后提醒」（24 小时）与「忽略此版本」，以及空状态页手动「检查更新」。
  - 一键安装支持流式下载 `antigravity-quickdoc.tar.gz`（适配 384MB 内存上限）、校验 `SHA256SUMS.txt` / GitHub 资产 SHA-256 摘要、纯 Node 流式安全解压（零符号链接、防路径穿越）、运行期动态推导插件安装目录并保留用户数据/配置、失败自动回滚至旧版，以及安装后一键触发 Sidecar 重启生效。

### Changed
- **文档与头图改版**：重构中英文 `README.md` / `README.en.md`，新增 1400×600 `assets/banner.svg` 头图、徽章与中英切换导航；新增英文更新日志 `CHANGELOG.en.md` 并与中文版互链；补充更新提示、关闭环境变量 `QUICKDOC_UPDATE_CHECK=0` 与 FAQ 说明。

---

## [1.3.0] - 2026-12-19

### Added
- **PPTX 基础编辑与页面管理（无损 OOXML 回写）**：`.pptx` 编辑模式新增顶栏与单页操作栏，支持新建幻灯片、复制页、删页、上下移动重排页序、添加文本框与删除段落，自动同步更新 `presentation.xml` / `.rels` / `[Content_Types].xml`。
- **Excel / CSV / TSV 表格选择、行列操作与排序筛选**：
  - 支持单击/拖拽选单元格区域、点行号选整行、点列标选整列、全选、方向键导航、`Ctrl+C` 复制 TSV 选区、实时计数/求和/均值统计与顶部公式栏编辑。
  - 支持上/下插入行、删除行、左/右插入列、删除列、按列升序/降序、列头多选值筛选弹窗（支持关键词搜索、全选/反选与一键清除），以及 `.xlsx` 工作表新建、双击重命名与删除（无损 OOXML 回写）。
- **常驻分屏大纲把手**：所有支持大纲/缩略图的格式均在左侧常驻显眼蓝色把手（带鼠标悬停弹出动画）；展开大纲时右侧正文平滑向右挤压分屏（不遮挡内容），收起恢复原宽，全格式自适应重排。
- **全格式查找高亮与源码框镜像高亮层**：代码、Markdown、HTML、SVG 源码编辑框新增与滚动条像素对齐的高亮背景层（黄色全部命中 + 橙色当前命中），即使焦点停在查找框也能清晰可见；表格命中同步高亮；超长单行代码查找自动横向滚动定位。
- **HTML 预览安全桥接与 SVG 图片画布**：新增只读 `/api/file/html-preview` 桥接（保持严格 sandbox，支持页内 `Ctrl+F` 高亮/滚动、缩放、锚点跳转与滚动位置恢复）；`.svg` 改用图片画布支持旋转 `↻`、背景切换 `◐` 与「预览 | 源码」双模式编辑。
- **支持浏览器拖拽无 `File.path` 文件直接打开**：新增 `/api/file/open-drop` 临时落盘通道（保留可执行文件后缀安全拦截）。

### Fixed
- **PDF 与 Office 转 PDF 长文档目录/大纲/跳转全面修复**：修复长文档目录跳转因懒加载占位高度偏小导致半路停住、智能目录低页码命中目录自身、大纲抽屉因漏删 `hidden` 打不开且丢子级、PDF 双重缩放、首次跳转顶栏页码重置为 `1/—`，以及 Word COM 导出 PDF 缺少标题书签大纲问题。
- **Word（`.docx`）精准定位修复**：排除页眉/页脚抢占正文标题 ID；修复段落外 `<w:bookmarkStart>` 原生目录跳转失效；过滤无样式中文文档点线/制表符目录行进入大纲与正文误判；修复窄侧栏缩放溢出与跨文件后退丢失缩放比例。
- **PPTX 页序、多链接与滚动页码修复**：按 `ppt/presentation.xml` `<p:sldIdLst>` 真实顺序解析与映射删页后内部跳页；修复空白链接吞掉同段后续链接与裸网址不可点；修复滚动幻灯片不更新顶栏页码；修复同源 iframe 场景外链误触发无效 sidecar IPC。
- **表格与 Markdown 定位修复**：修复表格超 500 行 / 超 80 列无法查找与跳转、纯 `#表名` 链接跳转失败、跳转后蓝色选框停留在 `A1`、跨文件后退丢失展开行；修复 Markdown 代码块 `#` 注释混入大纲、无空行/加粗/公式/重名标题跳转、下划线重复锚点（`#foo_bar-1`）与多行/有序列表文献引用；修复超长 `<pre>` 代码块内查找定位偏移及切换模式残留旧查找状态。
- **大图与深色模式体验修复**：超视口大图默认适应窗口且放大 + 旋转 90° 零负坐标裁切；修复深色模式下预览下拉菜单与顶部提示横幅文字对比度过低问题。

---

## [1.2.0] - 2026-12-16

### Added
- **全格式 `Ctrl+Click`（macOS `⌘+Click`）跳转与引用导航系统**：
  - 统一采用修饰键触发，避免阅读选字与双击编辑时误触；悬停显示手型光标与极简浮层提示，明确以徽章区分文档自带的 **「原链接」** 与纯文本自动识别的 **「智能匹配」**。
  - **PDF / Office 精确视图**：叠加原生 PDF Link 注释层（页内跳转与外链），并为无链接纯文本目录行与正文 `[1]` 参考文献提供智能页码/文献定位与悬浮预览；修复 PDF 大纲页码 0-based 偏移 1 页问题。
  - **Word（`.docx`）**：支持原生 `<a href>` / `_Toc` 目录书签跳转、纯文本目录智能匹配、正文 `[1]` 学术引用定位与裸 URL 识别。
  - **Markdown / PPTX / Excel / 代码**：支持标题锚点与本地相对文档（QuickDoc 内打开并计入历史）、PPTX 原生 `<a:hlinkClick>` 幻灯片/外链提取、Excel 单元格超链接与 `#Sheet!A1` 跨表定位、纯文本裸 URL 识别。
  - **Antigravity 内置浏览器联动**：`Ctrl+Click` 打开 `http(s)://` 链接时通过官方 `window.sidecar.ui.toggleAuxPane({ tabType: 'browserView', uri })` 直接在右侧内置浏览器标签页打开（脱离宿主独立运行时平滑回退）。
  - **跳转历史导航**：顶栏动态呈现 `←` / `→` 按钮并支持 `Alt+←` / `Alt+→` 跨位置/跨文件后退与前进。
  - **服务端安全接口**：新增 `POST /api/open-url`（仅放行 `http:`/`https:`/`mailto:`）与 `POST /api/file/resolve-link`（经 `path-guard.mjs` 校验本地相对路径与锚点）。

### Fixed
- **彻底修复保存 `.xlsx` 时公式、数据类型与样式丢失（Ref #1）**：
  - `sheet-editor.mjs` 读取阶段改用精确 0-based Excel 坐标并开启 `sheetStubs: true`（同步修复非 `A1` 起始工作表如 `B2:C3` 的坐标偏移问题），提取 `formulas` 映射并在双击公式单元格时直接编辑真实 `=公式`。
  - 写回阶段全面重构为基于 `JSZip` 的 **OOXML ZIP 无损增量补丁**：仅更新实际改动的 `<c>` 单元格，未改动单元格的公式（含跨表、命名区域、共享公式、数组公式）、数据类型、样式（`xl/styles.xml`）、超链接、合并单元格、图表与批注 100% 字节级原样保留。
  - 写入改动单元格时自动保持原 `s` 样式并正确编码数值/布尔/公式/`inlineStr`（保护 >15 位长编号不被转为科学计数法）；自动补齐 Excel 2010–365 新函数（`IFS`/`XLOOKUP`/`TEXTJOIN`/`FILTER`/`SORT`/`UNIQUE` 等 80+ 函数）的 `_xlfn.`/`_xlfn._xlws.` 前缀防止 `#NAME?`；编辑共享公式主/从单元格时自动物化同组独立公式；清除过期公式缓存 `<v>`、写入 `fullCalcOnLoad="1"` 并移除过期 `xl/calcChain.xml`，确保 Excel / WPS / LibreOffice / Numbers 打开即自动重算。
- **彻底修复双击 Markdown 再保存导致段落间空行减少（Ref #2）**：
  - 将 `app.js` Markdown 分块结构重构为无损 `{ text, sep }`（`splitMdBlocks` / `joinMdBlocks`），修复旧版 `split('\n')` 后错用 `join('')` 吃掉块边界换行符的问题，保证多空行、围栏代码块内空行与 CRLF 均 100% 逐字节恒等往返。
  - 修复 Markdown / 表格 / 代码双击编辑按 `Esc` 或未修改内容失焦时误触发 `markDirty()` 的问题；修复 Markdown 源码模式修改切回预览时未同步 `mdBlocks` 的问题；源码与行内编辑均保留原文件 CRLF/LF 行尾风格。
- **修复 Word / PPTX 无损编辑同类保真缺陷**：
  - `docx-editor.mjs`：跳过无实质变更的 no-op 段落重写以保护多 run 混排格式；多行编辑时清理旧 `<w:br/>`/`<w:cr/>`/`<w:tab/>` 避免尾部重复空行，同时保留分页/分栏符。
  - `pptx-editor.mjs`：多行文本拆分为符合 DrawingML 规范的同级 `<a:r>...</a:r><a:br/><a:r>...</a:r>` 并保持在 `<a:endParaRPr>` 之前；`<a:tab/>` 正确解析为 `\t` 并跳过 no-op 重写。
- **修复 `.md` 等 Electron 关联软件无法用系统默认软件打开及 `.js` 误执行风险**：
  - 新增 `cleanDesktopLaunchEnv()`，在唤起系统默认应用时自动剥离宿主 `ELECTRON_RUN_AS_NODE`、`NODE_OPTIONS` 及 `ANTIGRAVITY_*_TOKEN`（解决 `.md` 等关联 VS Code / Typora / Obsidian / Cursor 等 Electron 应用时静默退出的问题，同时防令牌外泄）。
  - Windows 下检测到 `.js`/`.py`/`.sh` 等脚本类后缀的默认 `open` 命令指向脚本解释器（如 `WScript.exe`）时，自动改走 `edit` 动词或弹出系统「打开方式」，杜绝误执行代码。
  - 新增 `validateExternalOpenPath()`，放行非预览白名单的普通文件（如 `.zip`/`.xmind`）走「用系统默认应用打开 ↗」，同时扩充拦截 `.hta`/`.wsf`/`.wsh`/`.jse`/`.vbe`/`.reg`/`.lnk` 等高危后缀；修复 PowerShell 捕获 `Win32 1155` 的异常解包并显式设置 `WindowStyle = Normal`。
- **修复顶栏最近文件下拉菜单横向排布**：修正 `.menu .menu-item` 样式优先级，改为竖向列表、文件名+路径两行排布与上下滚动。

---

## [1.1.1] - 2026-12-11

### Fixed
- **彻底修复多标签/多会话下打开文件无限转圈卡死问题**：定位根因为 Antigravity 后台保活多个侧边栏标签页，导致每个标签常驻的 `/api/file/watch` SSE 长连接占满 Chromium 单源 6 条 HTTP/1.1 连接上限，阻塞新标签加载首屏 HTML。现已改为零常驻连接的轻量 `GET /api/file/stat` 按需轮询（通过 `ResizeObserver` + `visibilitychange` 精确识别被 CSS 隐藏的后台标签并完全暂停轮询、切回瞬间触发检测），并对兼容 SSE 路由增加全局最大 2 连接 FIFO 自动淘汰保护。

### Changed
- **大幅优化打开文件速度与稳定性**：新增单次往返合并接口 `GET /api/file/open`（将打开文档的网络往返从 3 次压缩至 1 次，非 Office 格式跳过 COM 检测）；Office 注册表能力探测改为异步非阻塞并在启动后后台预热；`/vendor/*` 静态库启用 `ETag` / `304` 与强缓存；相对路径工作区解析增加 1.5s 超时防挂起。
- **补充压测与缓存用例**：`smoke.test.mjs` 新增 `/api/file/open`、`/api/file/stat`、`ETag 304`、SSE 超限淘汰与 12 路并发打开压力测试。

---

## [1.1.0] - 2026-12-11

### Added
- **极简底部多段引用栏**：划选文档文字点击「引用」后，在文档底部居中浮现极简卡片引用栏，支持单文档/跨文档连续叠加最多 12 条引用、逐条移除或一键清空。
- **直发当前主对话**：支持在引用栏内输入补充问题并按 `Enter` 直接发送到当前 Antigravity 主对话（`Shift+Enter` 换行，兼容中文输入法组合态）；服务端通过 `/_sidecar/send-message` 调用 `agentapi send-message --as-user` 以真实用户消息呈现，不再依赖受限于外部文档的 `addArtifactComment`。
- **保存后复核联动**：`Ctrl+S` 保存文档后 3.5 秒内点击「发给AI复核?」同步接入引用发送通道。
- **补充自动化冒烟测试**：新增 `HEAD /`、`/_sidecar/get-conversation-metadata`、`/_sidecar/send-message`、`/api/file/open-external` 参数校验及 `/api/file/watch` SSE 通道测试，并隔离宿主环境变量确保测试独立可复现。

### Fixed
- **修复右上角「用系统默认软件打开 (`↗`)」无响应问题**：移除在 Windows 下存在引号转义与特殊字符缺陷的 `cmd.exe /c start` 调用，改为 PowerShell `ProcessStartInfo`（`UseShellExecute = $true` + `-EncodedCommand` + 环境变量传参），完整支持中文路径、空格及 `&`/`()`/`[]` 字符，并在无文件关联（Win32 `1155`）时自动弹出系统「打开方式」对话框；同步兼容 macOS `open` 与 Linux `xdg-open`。
- **修复右侧辅助面板偶发转圈打不开问题**：修复静态文件路由对 `HEAD` 请求的处理，消除 `/api/file/watch` SSE 初始化时的变量时序异常并补充 `res.flushHeaders()` 与页面离开时的连接回收。
- **优化划词「引用」点击稳定性**：改用主键 `mousedown` 触发并加入防抖锁，避免选区失焦导致按钮点击失效。
- **修复无法预览插件/技能目录文档的问题**：细化 `~/.gemini/config/` 路径安全策略——继续严格拦截 `config.json`、`mcp_config.json` 等敏感配置与内部运行目录，同时放行用户插件与技能工作区（`plugins/`、`skills/`、`rules/`、`workflows/`）；同步优化深色模式下错误提示文字对比度与按钮显示逻辑。

---

## [1.0.0] - 2026-12-09

### Added
- 首个正式版本发布：支持 Word / PPT / Excel / PDF / Markdown / HTML / 代码 / 图片 / 音视频跨项目离线预览与无损原位编辑保存。
- 内置极简 36px 动态顶栏、左侧贴边隐藏大纲/幻灯片缩略图抽屉、`Ctrl+H` 全格式查找替换、保存前自动留底 10 份备份及 `mtimeMs` 乐观锁防覆盖。
- 提供 Windows / macOS / Linux 安装与卸载脚本，以及内置全部 `node_modules` 的开箱即用离线整合包。
