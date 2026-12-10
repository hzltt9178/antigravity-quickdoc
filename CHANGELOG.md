# Changelog

本项目遵循 [Semantic Versioning](https://semver.org/) 语义化版本规范。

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
