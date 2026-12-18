import * as vscode from 'vscode';
import type { LanguageClient } from 'vscode-languageclient/node';
import type { VbadminxApi } from './api';
import { getLanguageClient } from './languageClient';
import { createExtensionMcpBackend, type McpToolBackend } from './mcpBridge';

export interface ContextInput {
  mode: 'selection' | 'diagnostics' | 'symbols' | 'references';
  query?: string;
}

export function readContext(input: ContextInput, token: vscode.CancellationToken): string {
  if (token.isCancellationRequested) { throw new vscode.CancellationError(); }
  if (!vscode.workspace.isTrusted) { throw new Error('先信任工作区，再读取代码上下文。'); }
  if (input.mode !== 'selection' && input.mode !== 'diagnostics') {
    throw new Error('mode 必须为 selection 或 diagnostics。');
  }
  const editor = vscode.window.activeTextEditor;
  if (!editor || !/\.(bas|cls|frm)$/i.test(editor.document.uri.path)) {
    throw new Error('先打开工作区内的 .bas、.cls 或 .frm 文件。');
  }
  if (!vscode.workspace.getWorkspaceFolder(editor.document.uri)) {
    throw new Error('活动文件不属于当前工作区。');
  }
  const common = {
    semanticAnalysis: true,
    file: vscode.workspace.asRelativePath(editor.document.uri, true),
    documentVersion: editor.document.version,
  };
  if (input.mode === 'selection') {
    if (editor.selection.isEmpty) { throw new Error('先选择要提供给 AI 的代码。'); }
    const selected = editor.document.getText(editor.selection);
    const limit = 12_000;
    return JSON.stringify({
      ...common,
      range: { startLine: editor.selection.start.line + 1, endLine: editor.selection.end.line + 1 },
      code: selected.slice(0, limit),
      truncated: selected.length > limit,
    });
  }
  const all = vscode.languages.getDiagnostics(editor.document.uri);
  return JSON.stringify({
    ...common,
    note: '这些诊断来自编辑器中的诊断提供器，包括 VBAdminx。空列表不证明代码完全正确；未知类型可能限制分析。',
    diagnostics: all.slice(0, 100).map(item => ({
      line: item.range.start.line + 1,
      character: item.range.start.character + 1,
      severity: item.severity,
      message: item.message.slice(0, 1000),
      source: item.source,
    })),
    truncated: all.length > 100,
  });
}

export class VbaContextTool implements vscode.LanguageModelTool<ContextInput> {
  prepareInvocation(options: vscode.LanguageModelToolInvocationPrepareOptions<ContextInput>): vscode.PreparedToolInvocation {
    return {
      invocationMessage: '读取 VBA 上下文',
      confirmationMessages: {
        title: '读取 VBA 上下文',
        message: options.input.mode === 'selection'
          ? '允许聊天工具读取当前 VBA 文件的选中代码？结果将交给当前聊天模型。'
          : `允许聊天工具读取当前 VBA 文件的 ${options.input.mode} 上下文？结果将交给当前聊天模型。`,
      },
    };
  }

  async invoke(options: vscode.LanguageModelToolInvocationOptions<ContextInput>, token: vscode.CancellationToken): Promise<vscode.LanguageModelToolResult> {
    if (!['selection', 'diagnostics', 'symbols', 'references'].includes(options.input.mode)) { throw new Error('不支持的上下文模式。'); }
    if (options.input.mode === 'selection' || options.input.mode === 'diagnostics') {
      return new vscode.LanguageModelToolResult([new vscode.LanguageModelTextPart(readContext(options.input, token))]);
    }
    // 复用相同的工作区、信任与活动文件检查。
    readContext({ mode: 'diagnostics' }, token);
    const editor = vscode.window.activeTextEditor!;
    const client = getLanguageClient();
    if (!client) { throw new Error('VBA 语言服务器尚未启动。'); }
    const result = await client.sendRequest('vba/context', { uri: editor.document.uri.toString(), mode: options.input.mode, query: options.input.query, position: editor.selection.active }, token);
    const text = JSON.stringify({ semanticAnalysis: true, mode: options.input.mode, result });
    return new vscode.LanguageModelToolResult([new vscode.LanguageModelTextPart(text.length > 24000 ? JSON.stringify({ truncated: true, message: '结果过多，请缩小查询。' }) : text)]);
  }
}

/* -------------------------------------------------------------------------- */
/* 原生 VS Code LanguageModelTool：VBE / 同步 / 窗体 / 模块读写                  */
/* -------------------------------------------------------------------------- */

export interface VbaAgentToolDeps {
  api?: Pick<VbadminxApi, 'vbe' | 'sync' | 'forms' | 'language'>;
  client?: LanguageClient;
  backend?: McpToolBackend;
}

function agentBackend(deps: VbaAgentToolDeps): McpToolBackend {
  return deps.backend ?? createExtensionMcpBackend({
    api: deps.api,
    client: deps.client ?? getLanguageClient(),
  });
}

function assertAgentTrusted(): void {
  if (!vscode.workspace.isTrusted) { throw new Error('先信任工作区，再使用 VBA AI 工具。'); }
}

function agentCheckCancelled(token: vscode.CancellationToken): void {
  if (token.isCancellationRequested) { throw new vscode.CancellationError(); }
}

function agentToolResult(value: unknown): vscode.LanguageModelToolResult {
  const text = typeof value === 'string' ? value : JSON.stringify(value, null, 2);
  const limit = 80_000;
  const output = text.length > limit ? `${text.slice(0, limit)}\n…（结果过长，已截断）` : text;
  return new vscode.LanguageModelToolResult([new vscode.LanguageModelTextPart(output)]);
}

function requireAgentString(value: unknown, name: string): string {
  if (typeof value !== 'string' || !value.trim()) { throw new Error(`${name} 必须为非空字符串。`); }
  return value;
}

function optionalAgentString(value: unknown): string | undefined {
  return typeof value === 'string' && value.trim() ? value.trim() : undefined;
}

export interface VbaProjectTreeToolInput {
  project?: string;
}

export class VbaProjectTreeTool implements vscode.LanguageModelTool<VbaProjectTreeToolInput> {
  constructor(private readonly deps: VbaAgentToolDeps = {}) {}

  prepareInvocation(
    _options: vscode.LanguageModelToolInvocationPrepareOptions<VbaProjectTreeToolInput>,
    _token: vscode.CancellationToken,
  ): vscode.PreparedToolInvocation {
    return { invocationMessage: '读取 VBA 工程树' };
  }

  async invoke(
    options: vscode.LanguageModelToolInvocationOptions<VbaProjectTreeToolInput>,
    token: vscode.CancellationToken,
  ): Promise<vscode.LanguageModelToolResult> {
    agentCheckCancelled(token);
    assertAgentTrusted();
    const project = optionalAgentString(options.input?.project);
    return agentToolResult(await agentBackend(this.deps).getProjectTree(project));
  }
}

export interface VbaModuleToolInput {
  action: 'read' | 'write';
  project?: string;
  module: string;
  code?: string;
}

export class VbaModuleTool implements vscode.LanguageModelTool<VbaModuleToolInput> {
  constructor(private readonly deps: VbaAgentToolDeps = {}) {}

  prepareInvocation(
    options: vscode.LanguageModelToolInvocationPrepareOptions<VbaModuleToolInput>,
    _token: vscode.CancellationToken,
  ): vscode.PreparedToolInvocation {
    const input = options.input;
    if (input?.action === 'write') {
      return {
        invocationMessage: `写入 VBA 模块 ${input.module ?? ''}`,
        confirmationMessages: {
          title: '写入 VBA 模块',
          message: `允许 AI 工具用新代码覆盖模块“${input.module ?? ''}”${input.project ? `（工程 ${input.project}）` : ''}？该操作会修改源文件，且无法自动撤销。`,
        },
      };
    }
    return { invocationMessage: `读取 VBA 模块 ${input?.module ?? ''}` };
  }

  async invoke(
    options: vscode.LanguageModelToolInvocationOptions<VbaModuleToolInput>,
    token: vscode.CancellationToken,
  ): Promise<vscode.LanguageModelToolResult> {
    agentCheckCancelled(token);
    assertAgentTrusted();
    const input = options.input;
    const action = input?.action;
    const module = requireAgentString(input?.module, 'module');
    const project = optionalAgentString(input?.project);
    if (action === 'read') {
      return agentToolResult(await agentBackend(this.deps).readModule({ project, module }));
    }
    if (action === 'write') {
      if (typeof input?.code !== 'string') { throw new Error('写入模块时 code 必须为字符串。'); }
      return agentToolResult(await agentBackend(this.deps).writeModule({ project, module, code: input.code }));
    }
    throw new Error('action 必须为 read 或 write。');
  }
}

export interface VbaExecToolInput {
  action: 'runMacro' | 'evaluateImmediate';
  project: string;
  component?: string;
  procedure?: string;
  args?: unknown[];
  expression?: string;
}

export class VbaExecTool implements vscode.LanguageModelTool<VbaExecToolInput> {
  constructor(private readonly deps: VbaAgentToolDeps = {}) {}

  prepareInvocation(
    options: vscode.LanguageModelToolInvocationPrepareOptions<VbaExecToolInput>,
    _token: vscode.CancellationToken,
  ): vscode.PreparedToolInvocation {
    const input = options.input;
    if (input?.action === 'runMacro') {
      const target = [input.project, input.component, input.procedure].filter(Boolean).join('.');
      return {
        invocationMessage: `运行 VBA 宏 ${target}`,
        confirmationMessages: {
          title: '运行 VBA 宏',
          message: `允许 AI 工具在已连接的 VBE 宿主中运行宏 ${target || '(未指定)'}${Array.isArray(input.args) && input.args.length ? `，参数：${JSON.stringify(input.args).slice(0, 300)}` : ''}？宏可能修改文档或外部状态。`,
        },
      };
    }
    const expression = typeof input?.expression === 'string' ? input.expression.slice(0, 120) : '';
    return {
      invocationMessage: `计算立即窗口表达式 ${expression}`,
      confirmationMessages: {
        title: '计算立即窗口表达式',
        message: `允许 AI 工具在已连接的 VBE 宿主中计算立即窗口表达式“${expression}”？表达式可能产生副作用。`,
      },
    };
  }

  async invoke(
    options: vscode.LanguageModelToolInvocationOptions<VbaExecToolInput>,
    token: vscode.CancellationToken,
  ): Promise<vscode.LanguageModelToolResult> {
    agentCheckCancelled(token);
    assertAgentTrusted();
    const input = options.input;
    const project = requireAgentString(input?.project, 'project');
    if (input?.action === 'runMacro') {
      const component = requireAgentString(input.component, 'component');
      const procedure = requireAgentString(input.procedure, 'procedure');
      if (input.args !== undefined && !Array.isArray(input.args)) { throw new Error('args 必须为数组。'); }
      return agentToolResult(await agentBackend(this.deps).runMacro({
        project,
        component,
        procedure,
        args: input.args,
      }));
    }
    if (input?.action === 'evaluateImmediate') {
      const expression = requireAgentString(input.expression, 'expression');
      return agentToolResult(await agentBackend(this.deps).evaluateImmediate({ project, expression }));
    }
    throw new Error('action 必须为 runMacro 或 evaluateImmediate。');
  }
}

export interface VbaSyncToolInput {
  action?: 'status' | 'syncNow' | 'pullAll' | 'pushAll';
  project?: string;
  component?: string;
}

export class VbaSyncTool implements vscode.LanguageModelTool<VbaSyncToolInput> {
  constructor(private readonly deps: VbaAgentToolDeps = {}) {}

  prepareInvocation(
    options: vscode.LanguageModelToolInvocationPrepareOptions<VbaSyncToolInput>,
    _token: vscode.CancellationToken,
  ): vscode.PreparedToolInvocation {
    const input = options.input;
    const action = input?.action ?? 'status';
    if (action === 'status') { return { invocationMessage: '读取 VBE 同步状态' }; }
    return {
      invocationMessage: `执行 VBE 同步：${action}`,
      confirmationMessages: {
        title: '执行 VBE 同步',
        message: `允许 AI 工具执行 VBE 同步动作 ${action}${input?.project ? `（工程 ${input.project}）` : ''}？此操作可能读取或覆盖本地模块与 VBE 中的代码。`,
      },
    };
  }

  async invoke(
    options: vscode.LanguageModelToolInvocationOptions<VbaSyncToolInput>,
    token: vscode.CancellationToken,
  ): Promise<vscode.LanguageModelToolResult> {
    agentCheckCancelled(token);
    assertAgentTrusted();
    const input = options.input;
    const action = input?.action ?? 'status';
    if (action !== 'status' && action !== 'syncNow' && action !== 'pullAll' && action !== 'pushAll') {
      throw new Error('action 必须为 status、syncNow、pullAll 或 pushAll。');
    }
    return agentToolResult(await agentBackend(this.deps).syncVbe({
      action,
      project: optionalAgentString(input?.project),
      component: optionalAgentString(input?.component),
    }));
  }
}

export interface VbaFormToolInput {
  action: 'get' | 'update';
  project?: string;
  module: string;
  controlName?: string;
  properties?: Record<string, unknown>;
}

export class VbaFormTool implements vscode.LanguageModelTool<VbaFormToolInput> {
  constructor(private readonly deps: VbaAgentToolDeps = {}) {}

  prepareInvocation(
    options: vscode.LanguageModelToolInvocationPrepareOptions<VbaFormToolInput>,
    _token: vscode.CancellationToken,
  ): vscode.PreparedToolInvocation {
    const input = options.input;
    if (input?.action === 'update') {
      return {
        invocationMessage: `修改窗体控件 ${input.controlName ?? ''}`,
        confirmationMessages: {
          title: '修改 VBA 窗体控件',
          message: `允许 AI 工具修改模块“${input.module ?? ''}”中控件“${input.controlName ?? ''}”的属性？该操作会修改 .frm 设计段源文件。`,
        },
      };
    }
    return { invocationMessage: `读取 VBA 窗体设计 ${input?.module ?? ''}` };
  }

  async invoke(
    options: vscode.LanguageModelToolInvocationOptions<VbaFormToolInput>,
    token: vscode.CancellationToken,
  ): Promise<vscode.LanguageModelToolResult> {
    agentCheckCancelled(token);
    assertAgentTrusted();
    const input = options.input;
    const action = input?.action;
    const module = requireAgentString(input?.module, 'module');
    const project = optionalAgentString(input?.project);
    if (action === 'get') {
      return agentToolResult(await agentBackend(this.deps).getFormDesign({ project, module }));
    }
    if (action === 'update') {
      const controlName = requireAgentString(input?.controlName, 'controlName');
      const properties = input?.properties;
      if (!properties || typeof properties !== 'object' || Array.isArray(properties)) {
        throw new Error('properties 必须为属性对象。');
      }
      return agentToolResult(await agentBackend(this.deps).updateFormControl({
        project,
        module,
        controlName,
        properties,
      }));
    }
    throw new Error('action 必须为 get 或 update。');
  }
}

/**
 * 注册 5 个原生 VS Code LanguageModelTool（vba_project_tree / vba_module_rw /
 * vba_vbe_exec / vba_vbe_sync / vba_form_design），并加入上下文订阅。
 * 调用方需在 package.json 的 `contributes.languageModelTools` 声明同名工具。
 */
export function registerVbaAgentTools(
  context: vscode.ExtensionContext,
  deps: VbaAgentToolDeps = {},
): vscode.Disposable[] {
  if (typeof vscode.lm?.registerTool !== 'function') { return []; }
  const disposables: vscode.Disposable[] = [
    vscode.lm.registerTool('vba_project_tree', new VbaProjectTreeTool(deps)),
    vscode.lm.registerTool('vba_module_rw', new VbaModuleTool(deps)),
    vscode.lm.registerTool('vba_vbe_exec', new VbaExecTool(deps)),
    vscode.lm.registerTool('vba_vbe_sync', new VbaSyncTool(deps)),
    vscode.lm.registerTool('vba_form_design', new VbaFormTool(deps)),
  ];
  context.subscriptions.push(...disposables);
  return disposables;
}
