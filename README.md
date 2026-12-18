# VBAdminx

[![CI](https://github.com/lilixxs/vbadminx-vscode/actions/workflows/ci.yml/badge.svg)](https://github.com/lilixxs/vbadminx-vscode/actions/workflows/ci.yml)
[![Marketplace](https://img.shields.io/visual-studio-marketplace/v/lilixxs.vbadminx-vscode?label=Marketplace&logo=visualstudiocode)](https://marketplace.visualstudio.com/items?itemName=lilixxs.vbadminx-vscode)
[![Installs](https://img.shields.io/visual-studio-marketplace/i/lilixxs.vbadminx-vscode)](https://marketplace.visualstudio.com/items?itemName=lilixxs.vbadminx-vscode)
[![Release](https://github.com/lilixxs/vbadminx-vscode/actions/workflows/release.yml/badge.svg)](https://github.com/lilixxs/vbadminx-vscode/actions/workflows/release.yml)

VS Code 扩展（`vbadminx-vscode` 0.3.2，显示名 **VBAdminx**）：用于在 VS Code 中替代 VBA VBE 编辑器的开发套件，提供 **VBA 工程资源管理器树视图**、**Windows Excel VBE COM 连接与双向实时同步**、**原生 VBA 调试与立即窗口**、**交互式 `.frm` 窗体设计器与 VBE 原生窗体嵌入**、**离线及 `vbe:` 虚拟文档语言服务器（LSP）**、**COM 可移植类型索引**、**对外扩展 API v1.0**、**HTTP/Stdio MCP 服务**与 **原生 VS Code AI Agent 工具**。

- 首版需求：[docs/requirements.md](docs/requirements.md) ｜ 实现与验证细节：[docs/implementation.md](docs/implementation.md)
- 功能总览与截图：[docs/features.md](docs/features.md) ｜ Langium 评估：[docs/langium-evaluation.md](docs/langium-evaluation.md)
- CI/CD（自动构建与发布）：[docs/ci-cd.md](docs/ci-cd.md)
- AI 协议与安全约束：[docs/ai-prototype.md](docs/ai-prototype.md) ｜ 术语：[GLOSSARY.md](GLOSSARY.md)
- 离线语言服务可在无 Office、无网络、跨平台环境下独立工作；仅在线 VBE 连接、实机宏调试、窗口截图和 Windows 注册表类型库提取依赖 Windows Excel COM 与宿主配置（`AccessVBOM`）。

## 0.3.x 新增

- **VBA 工程资源管理器侧栏树（`vbadminxProjectTree`）**：在活动栏「VBAdminx VBE」视图按 VBE 层级展示工程、`Microsoft Excel Objects`（含 `CodeName (SheetName)`）、`Forms`、`Modules`、`Class Modules`、`References` 及过程成员；离线工程与已连接 VBE 工程隔离显示，支持 `vbe:` 虚拟文档实时 LSP 解析（补全、诊断、跳转与头行偏移校正）。
- **Windows VBE COM 连接与双向实时同步**：通过持久 PowerShell STA COM 桥（`scripts/vbe-bridge.ps1`、`PowerShellVbeTransport`）与 `VbeManager` / `VbeFileSystemProvider` / `VbeSyncManager` 接入本机 Excel VBE；支持 `realtime`（默认，轮询间隔 `vbadminx.vbe.pollIntervalMs`）、`onSave`、`manual` 三种双向同步模式、回声抑制、冲突决策与 `.frm` 设计块增量同步；非 Windows 环境自动降级保护，不影响离线能力。
- **原生 VS Code 调试器与立即窗口（`type: "vba"`）**：集成原生调试会话、断点、`stackTrace`、`scopes`/`variables` 与调试控制台（立即窗口 `?` / `Debug.Print` / 语句求值）；支持离线本地解释执行（`VbaRuntime`，跨模块兄弟文件自动装载）以及连接 Excel VBE 后的协作式断点、单步（`stepOver` / `stepIn` / `stepOut`）、变量检验、表达式求值和退出自动恢复原模块。
- **交互式 `.frm` 窗体设计器与 VBE 原生界面嵌入**：支持 **交互设计器**（工具箱新增控件、拖拽与 8 句柄缩放、属性面板、双击事件生成并定位代码行）、**VBE 原生界面嵌入**（轮询窗口截图并支持前置、贴靠与切换代码窗口）与 **只读预览** 三模式切换，并在连接 VBE 时双向更新窗体控件属性。
- **对外扩展 API（`1.0`）、MCP 服务与 AI Agent 工具**：
  - `activate()` 返回 `VbadminxApi`（`apiVersion: "1.0"`），暴露 `vbe`、`sync`、`debug`、`forms`、`language`、`mcp` 子域及向后兼容字段 `provider` / `client`；
  - 默认启动受 Bearer Token 与工作区信任保护的本地 Streamable HTTP MCP 桥，并通过 `mcpServerDefinitionProviders`（`vbadminx-mcp`）注册给 VS Code；另提供独立 Stdio MCP 服务（`dist/mcp-server.bundle.js`，支持桥接代理与 `--workspace` 离线模式）；
  - 在保留只读工具 `get_vba_context` 的基础上，新增原生 `languageModelTools`：`vba_project_tree`、`vba_module_rw`、`vba_vbe_exec`、`vba_vbe_sync`、`vba_form_design`。

## 0.2.x 演进能力

- **COM 自动查找与便携索引**：设置 `vbadminx.com.softwareList`，通过 `VBAdminx: 从已安装软件查找 COM 类型库` 或 `scripts/export-com.ps1` 提取 `.vba/type-indexes/` 并全平台导入/导出。
- **符号面板与多语言**：`VBA 符号` 视图（`vbadminxSymbols`）与 `auto` / `en` / `zh-cn` / `zh-tw` / `ja` / `ko` 本地化切换（`vbadminx.language`）。
- **代码片段与 Excel 内建宿主模型**：内置/自定义 VBA 代码片段（`vbadminx.snippets.customPath`），并在 `host` 为 `Excel`（或未配置）时自动注入 `Worksheet`、`Workbook`、`Range`、`Cells` 等常见对象模型。

## 安装

- **VS Code Marketplace**：<https://marketplace.visualstudio.com/items?itemName=lilixxs.vbadminx-vscode>
- 命令行：`code --install-extension lilixxs.vbadminx-vscode`
- 离线安装：从 [GitHub Releases](https://github.com/lilixxs/vbadminx-vscode/releases) 下载 `.vsix`，在扩展视图右上角 `...` → **从 VSIX 安装...**。

## 环境要求

| 项 | 要求 |
|----|------|
| Node.js | 22（编译与 AI 客户端依赖 Node 22 原生 `fetch`） |
| npm | 随 Node 22 安装 |
| VS Code | `^1.104.0`（`package.json` engines），宿主实测 1.104.3 与 1.150.0 |
| 实机 VBE 功能（可选） | Windows + Microsoft Excel，且需开启「信任对 VBA 工程对象模型的访问」（`AccessVBOM`） |
| 网络 | `npm ci` 需要网络；日常离线 LSP / 离线调试 / 本地单元测试无外网请求，`smoke:go` 访问模型上游 |

PowerShell 若拦截 `npm.ps1`，改用 `npm.cmd`。

## 快速开始

```powershell
npm ci
npm run typecheck
npm run compile   # tsc + esbuild 打出 dist/extension.bundle.js、dist/server.bundle.js、dist/mcp-server.bundle.js
# 在 VS Code 中按 F5 启动扩展开发宿主
```

F5 使用 `.vscode/launch.json` 中的「运行 VBAdminx」，先执行 `npm: compile` 再打开宿主。**改源码后必须重编译**：F5 与 VSIX 都运行 bundle（`.vscodeignore` 保留 `scripts/export-com.ps1`、`scripts/discover-com.ps1` 与 `scripts/vbe-bridge.ps1`）。

离线体验与开发调试：在开发宿主打开 `examples/`（含 `vba-project.json`、`Demo.bas`、`Caller.bas`、`LoginForm.frm`），即可体验补全、悬停、跨文件跳转、重命名预览、格式化、工程树、交互式窗体设计器与本地 `vba` 调试；连接本机 Excel VBE 请执行命令 `VBAdminx: 连接 VBE 编辑器`。

## 语言功能（已实现）

补全（含成员补全与 `With` 隐式成员）、悬停、定义跳转、引用查询、文档/工作区符号、签名提示、确定引用重命名（推断候选默认不勾选 + 差异预览后应用）、文档与选区格式化、代码折叠、语义高亮、语法与语义诊断、快速修复（统一大小写、插入局部声明，均先预览），并同时作用于工作区文件与 `vbe:` 实时文档。

- 解析器是**容错的结构级分析器，不是 VBA 编译器**：诊断不等同编译结论；无法判定的条件编译分支整段排除并给 Information；缺类型/宿主信息只提示不报确定错误。
- 工程以 `vba-project.json` 隔离（显式配置优先，无配置时识别 `模块/类模块/表格对象/窗体` 四目录布局）；文件 URI 经 `canonicalUri()` 归一，避免 Windows 盘符差异产生重复模块。
- 工作区文件仅支持 UTF-8（可带 BOM）：非 UTF-8 文件暂停语义分析并提示在扩展外转换；打开时按磁盘字节保留 BOM 状态。

详见 [docs/implementation.md](docs/implementation.md)。

## 工程配置与 COM 类型索引

- `VBAdminx: 创建工程配置` 生成 `vba-project.json`（字段：`name`、`host`、`targetBits`、`constants`、`modules`、`typeIndexes`、`references`；`references` 必填 `name/guid/major/minor/lcid/bitness` 显式版本）。JSON 校验绑定 `schemas/vba-project.schema.json`，示例见 `examples/vba-project.json`。
- `导入 COM 类型索引` / `导出 COM 类型索引`：全平台可用，写出无 BOM UTF-8；**导入后需手工把索引路径加入 `typeIndexes`，扩展不静默改工程配置**。
- `从 Windows 类型库提取 COM 索引`：仅 Windows 扩展主机，运行 `scripts/export-com.ps1`（`LoadTypeLibEx(REGKIND_NONE)`，不注册、不执行、不启动 Office），位数必须显式选择。
- 实测报告 `output/com-check.json`：stdole2.tlb 提取成功，**13 types / 90 members**。

## 对外 API、MCP 与 AI Agent 工具

- **扩展 API（`VbadminxApi`，`apiVersion: "1.0"`）**：其他扩展通过 `vscode.extensions.getExtension('lilixxs.vbadminx-vscode')?.activate()` 获取，包含 `vbe`、`sync`、`debug`、`forms`、`language`、`mcp` 子域及兼容字段 `provider`、`client`。
- **MCP 服务**：设置 `vbadminx.mcp.enabled`（默认 `true`）后在受信任工作区启动本地回环 Streamable HTTP 服务（随机 Bearer Token 鉴权）并注册 `vbadminx-mcp`；亦可直接运行 `node dist/mcp-server.bundle.js --workspace <dir>` 启动独立 Stdio MCP 服务或通过 `--bridge-url` / `--token` 代理连接扩展宿主。命令 `VBAdminx: 查看 MCP 服务信息与配置` 可查看实时地址与接入片段。
- **Go 模型适配器**：vendor `vbadminx-go`（显示为「VBAdminx · OpenCode Go」），支持 `magpie`（`http://127.0.0.1:3425/v1`）与 `direct` 模式，密钥仅存 SecretStorage 或 `OPENCODE_GO_API_KEY`。协议细节见 [docs/ai-prototype.md](docs/ai-prototype.md)。
- **AI 工具列表**（均带工作区信任与确认约束）：
  - `get_vba_context`（`#vbaContext`，只读：选区、诊断、工程符号、确定引用）
  - `vba_project_tree`（`#vbaProjectTree`，工程树与组件成员）
  - `vba_module_rw`（`#vbaModule`，工作区或 VBE 模块读写）
  - `vba_vbe_exec`（`#vbaExec`，在已连接 VBE 运行宏或执行立即窗口表达式）
  - `vba_vbe_sync`（`#vbaSync`，同步状态查询或执行双向同步）
  - `vba_form_design`（`#vbaFormDesign`，读取或修改 `.frm` / VBE 窗体控件属性）

## 命令

| 命令 ID | 标题 |
|---------|------|
| `vbadminx.projectStatus` | 查看工程索引 |
| `vbadminx.createProject` | 创建工程配置 |
| `vbadminx.importTypeIndex` | 导入 COM 类型索引 |
| `vbadminx.exportTypeIndex` | 导出 COM 类型索引 |
| `vbadminx.extractComTypeIndex` | 从 Windows 类型库提取 COM 索引 |
| `vbadminx.discoverCom` | 从已安装软件查找 COM 类型库 |
| `vbadminx.openSettings` | 打开设置 |
| `vbadminx.editSnippets` | 编辑 VBA 代码片段 |
| `vbadminx.previewForm` | 预览窗体 |
| `vbadminx.openFormDesigner` | 打开窗体设计器 / VBE 视图 |
| `vbadminx.vbeConnect` | 连接 VBE 编辑器 |
| `vbadminx.vbeDisconnect` | 断开 VBE 连接 |
| `vbadminx.vbeSyncNow` | 立即与 VBE 双向同步 |
| `vbadminx.vbeSyncPull` | 从 VBE 拉取到工作区 |
| `vbadminx.vbeSyncPush` | 将工作区推送到 VBE |
| `vbadminx.vbeAddModule` | 新建 VBE 组件 |
| `vbadminx.vbeRenameComponent` | 重命名 VBE 组件 |
| `vbadminx.vbeDeleteComponent` | 删除 VBE 组件 |
| `vbadminx.vbeRunComponentMacro` | 运行宏 |
| `vbadminx.vbeFocusNativeWindow` | 前置原生 VBE 窗口 |
| `vbadminx.vbeProjectTree.open` | 打开工程树项 |
| `vbadminx.vbeProjectTree.refresh` | 刷新 VBA 工程树 |
| `vbadminx.vbeProjectTree.focus` | 聚焦 VBA 工程树 |
| `vbadminx.runMacro` | 运行 VBA 宏 |
| `vbadminx.debugMacro` | 调试 VBA 宏 |
| `vbadminx.openImmediateWindow` | 打开立即窗口（调试控制台） |
| `vbadminx.showMcpInfo` | 查看 MCP 服务信息与配置 |
| `vbadminx.configureGo` | 配置 OpenCode Go API Key |
| `vbadminx.clearGoKey` | 删除保存的 OpenCode Go API Key |
| `vbadminx.testGo` | 验证 Go 模型连接 |
| `vbadminx.previewContext` | 预览只读 VBA 上下文 |
| `vbadminx.refreshSymbols` / `symbolsOptions` / `symbolsGoto` / `symbolsFindReferences` / `symbolsRename` / `workspaceSymbols` / `focusSymbols` | 符号树视图操作与导航 |

另有内部命令 `vbadminx.previewEdit`（快速修复差异预览，由诊断快速修复触发，不出现在命令面板贡献项中）。

## 脚本

| 命令 | 作用 | 网络/额度 |
|------|------|-----------|
| `npm run typecheck` | `tsc --noEmit` | 无 |
| `npm test` | 编译后运行 `dist/test/*.test.js`（共 16 个测试文件） | 无 |
| `npm run test:host` | 隔离配置宿主内集成检查，报告写 `output/vscode-api-check.json` | 测试请求仅发本机 |
| `npm run benchmark` | in-process 解析/语言服务 CPU 计时，写 `output/benchmark.json` | 无 |
| `npm run benchmark:lsp` | 真实 LSP 子进程 + 磁盘 + JSON-RPC 计时，写 `output/lsp-benchmark.json` | 无 |
| `npm run capture` | Playwright 截图到 `output/screenshots/` | 无 |
| `npm run preview:form` | 渲染 `examples/LoginForm.frm` 的窗体预览截图到 `output/screenshots/09-form-preview.png` | 无 |
| `npm run package` | 编译并打包 `output/vbadminx-vscode-<version>.vsix` | 无 |
| `npm run verify:package` | 对比安装包、当前构建与隔离安装运行时，生成交付验收报告 | 无 |
| `npm run smoke:go` | 真实模型两轮工具往返 | **消耗订阅额度**，只发合成示例 |
| `node scripts/check-sample.cjs <导出目录>` | 只读诊断普查，写 `output/sample-check.json`（不含源码文本） | 无 |

`test:host` 与 `capture` 可用 `VSCODE_EXECUTABLE_PATH` 指定新版 VS Code；未指定且无标准安装时使用 `@vscode/test-electron` 下载 1.104.3。

## 验证状态

已通过（本机 Windows 实测）：

- **`npm run typecheck` 与 `npm test`**：TypeScript 严格检查通过；单元测试 **209 / 209 通过**（16 个测试文件，0 失败，见 `output/unit-test-check.json`），覆盖 LSP、容错解析、COM 类型索引、工程树、`vbe:` 实时文档、双向同步、离线与 VBE HTTP 调试协议、交互窗体设计器及 MCP HTTP/Stdio 服务。
- **`npm run test:host`**：在本机 **VS Code 1.150.0** 及基线 **VS Code 1.104.3** 上 **38 / 38** 项检查全部通过（`failed: []`，见 `output/vscode-api-check.json`），包含 `vbadminxApiV1`、`newCommandsRegistered`、`agentToolsRegistered`、`vbeProjectTreeLsp`、`mcpHttpBridge`、`nativeVbaDebugAndImmediate`、`formDesignerOpen` 等。
- **Windows Excel 16 COM 实机全链路验证**：使用临时 `.xlsm` 工作簿验证 `PowerShellVbeTransport` + `VbeManager` 连接、`VbaDebugSession` 真实 VBE 断点命中 / 调用栈 / 局部变量 / 立即窗口求值（`? total`）/ 单步（`next`）后变量更新 / 结束清理临时调试模块并恢复源码、`VbeSyncManager` 双向 `pullAll` / `pushAll`、`buildVbeTreeModel`、`UserForm` 控件添加与属性设置及窗口截图（`1938x1619`）。
- **打包验证 (`npm run package`)**：产出安装包包含 `dist/extension.bundle.js`、`dist/server.bundle.js`、`dist/mcp-server.bundle.js` 及 `scripts/vbe-bridge.ps1`、`scripts/export-com.ps1`、`scripts/discover-com.ps1`。
- **基准与样例检查**：`npm run benchmark:lsp`（`output/lsp-benchmark.json`）、`output/sample-check.json`、stdole2.tlb 提取（13 types / 90 members）及 `npm run smoke:go`（代理模式）此前已测通过。

未验证 / 注意事项：

- GitHub Actions Linux `ubuntu-latest` 上的 `VS Code 宿主集成检查`（`xvfb-run -a npm run test:host`）最近一次运行返回失败（未在无图形界面的远程 Linux 容器中进一步排查），本机 Windows `1.104.3` 与 `1.150.0` 宿主测试均已通过。
- macOS / Linux 上的非 Windows 降级路径由单元测试覆盖，未在实机 macOS / 桌面 Linux 上单独跑交互宿主验收。
- 官方 `direct` 模型模式未实连（无独立 API Key）。

## 已知限制

- 容错结构级解析与离线 `VbaRuntime` 解释器不覆盖完整 VBA COM 运行时与全部类/对象成员动态分发语义；在连接 Excel VBE 时，复杂即时求值依赖 VBE 宿主执行环境。
- `.frx` 二进制资源（图片等）在离线 `.frm` 渲染中以占位呈现；接入实机 VBE 时可通过 VBE 原生界面视图查看真实窗口画面。
- 多语言覆盖扩展界面与清单本地化；语言服务器诊断与部分系统消息以简体中文为主。
- Excel 内建宿主模型是常用对象的近似声明；需要完整元数据时请导入对应版本的真实 COM 类型索引。

## 参考

- VS Code AI 工具：https://code.visualstudio.com/api/extension-guides/ai/tools
- VS Code 语言模型聊天 provider：https://code.visualstudio.com/api/extension-guides/ai/language-model-chat-provider
- VS Code MCP 服务定义提供器：https://code.visualstudio.com/api/extension-guides/ai/mcp
- LSP 规范：https://microsoft.github.io/language-server-protocol/
- OpenCode Go：https://opencode.ai/v2/docs/console/go
- OpenCode API：https://opencode.ai/v2/docs/console/api
