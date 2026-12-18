# QuickDoc 开发期通用修复查验台（DEV ONLY）

> **仅用于本地开发与回归查验，绝不打入发版包 `antigravity-quickdoc.tar.gz`。**

## 30 秒用法

1. 为本次修复新建一份 `cases.json`（格式参考 `cases.example.json`），列出每个待核验条目的 `id`、`fmt`、`title`、`file`、`issue`、`stepsHtml`（及可选 `extra` / `extras` 副样本）。
2. 启动查验台代理服务：

```powershell
node dev-tools/verify/server.mjs --cases <你的cases.json路径> --fixtures <样本目录> --port 48735
```

3. 浏览器打开输出的地址 `http://127.0.0.1:48735/verify`：
   - 左侧卡片列表支持一键加载到右侧 QuickDoc、独立新标签打开、标定 `✓ 通过` / `✗ 打回`、按状态筛选、本地进度持久化。
   - 右侧支持一键切换 **`自适应 100%`** 与 **`模拟窄侧栏 540px`**，实时复现 Antigravity 侧边栏窄宽布局。

## 可选参数

| 参数 | 环境变量 | 说明 |
| :--- | :--- | :--- |
| `--cases` | `QD_VERIFY_CASES` | 用例 JSON 文件路径（默认 `cases.example.json`） |
| `--fixtures` | `QD_FIXTURES_DIR` | 样本文件根目录（覆盖 `cases.json` 中的 `fixturesDir`） |
| `--viewer` | `QD_VIEWER_ROOT` | 指向要测试的 `sidecars/viewer` 目录（可跨工作树指向任意分支！） |
| `--port` | `VERIFY_PORT` | 查验台监听端口（默认 `48735`） |
| `--title` | — | 自定义顶部标题 |
