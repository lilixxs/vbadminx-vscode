import { promises as fs } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import type { LanguageClient } from 'vscode-languageclient/node';
import type { GoProvider } from './provider';
import type { FormDesign } from './formDesign';
import type {
  VbeBridgeEvent,
  VbeBridgeTransport,
  VbeComponentCodeResult,
  VbeComponentInfo,
  VbeComponentKind,
  VbeConnectOptions,
  VbeConnectResult,
  VbeConnectionStatus,
  VbeFormDesignerSnapshot,
  VbeImmediateResult,
  VbeMacroResult,
  VbeProjectInfo,
  VbeSyncConflict,
  VbeSyncMapping,
} from './vbe/types';
import { formatVba, type FormatOptions } from './language/formatter';
import { MCP_SERVER_NAME, MCP_SERVER_VERSION, MCP_TOOLS } from './mcpBridge';

export const VBADMINX_API_VERSION = '1.0' as const;

/** 与 VS Code `Event` 用法一致的最小订阅接口，避免 API 模块强制依赖 vscode 运行时。 */
export type ApiEvent<T> = (listener: (event: T) => void) => { dispose(): void };

export interface VbeStatus {
  status: VbeConnectionStatus;
  connected: boolean;
  hostApp?: string;
  hostVersion?: string;
  pid?: number;
  projects: VbeProjectInfo[];
  message?: string;
}

export interface VbeSyncResult {
  ok: boolean;
  action: 'syncNow' | 'pullAll' | 'pushAll';
  project?: string;
  component?: string;
  pulled?: number;
  pushed?: number;
  skipped?: number;
  conflicts?: VbeSyncConflict[];
  message?: string;
  at?: number;
}

export interface VbeSyncEvent {
  type: 'syncNow' | 'pullAll' | 'pushAll' | 'changed' | 'error';
  result?: VbeSyncResult;
  project?: string;
  component?: string;
  message?: string;
  at: number;
}

export interface VbeSyncProvider {
  getMappings(): Promise<VbeSyncMapping[]> | VbeSyncMapping[];
  getConflicts(): Promise<VbeSyncConflict[]> | VbeSyncConflict[];
  syncNow?(project?: string, component?: string): Promise<VbeSyncResult> | VbeSyncResult;
  pullAll?(project?: string): Promise<VbeSyncResult> | VbeSyncResult;
  pushAll?(project?: string): Promise<VbeSyncResult> | VbeSyncResult;
  onDidSync?(listener: (event: VbeSyncEvent) => void): { dispose(): void };
}

export interface VbeDebugBreakpoint {
  project?: string;
  component: string;
  line: number;
}

export interface VbeDebugStartOptions {
  project: string;
  component?: string;
  procedure: string;
  args?: unknown[];
  breakpoints?: VbeDebugBreakpoint[];
}

export interface VbeDebugState {
  active: boolean;
  mode?: 'design' | 'run' | 'break' | 'stepInto' | 'stepOver' | 'stepOut';
  project?: string;
  component?: string;
  procedure?: string;
  line?: number;
  message?: string;
}

export interface VbeDebugStartResult {
  started: boolean;
  state: VbeDebugState;
  macro?: VbeMacroResult;
  message?: string;
}

export interface VbeDebugProvider {
  startDebugging?(options: VbeDebugStartOptions): Promise<VbeDebugStartResult> | VbeDebugStartResult;
  stopDebugging?(): Promise<void> | void;
  evaluateImmediate?(expression: string, project?: string): Promise<VbeImmediateResult> | VbeImmediateResult;
}

export interface VbeFormsProvider {
  getFormDesign?(project: string, component: string): Promise<VbeFormDesignerSnapshot | FormDesign> | VbeFormDesignerSnapshot | FormDesign;
  openFormDesigner?(project: string, component: string): Promise<void> | void;
  updateFormControl?(
    project: string,
    component: string,
    controlName: string,
    properties: Record<string, unknown>,
  ): Promise<VbeFormDesignerSnapshot | FormDesign> | VbeFormDesignerSnapshot | FormDesign;
}

export interface LanguageProjectTreeModule {
  name: string;
  kind: VbeComponentKind;
  uri: string;
  relativePath: string;
  sheetName?: string;
  lineCount?: number;
}

export interface LanguageProjectTreeProject {
  name: string;
  root: string;
  modules: LanguageProjectTreeModule[];
  errors: string[];
  config?: Record<string, unknown>;
}

export interface LanguageProjectTree {
  projects: LanguageProjectTreeProject[];
}

export interface LanguageDiagnosticsQuery {
  project?: string;
  module?: string;
}

export interface LanguageReferencesQuery {
  uri: string;
  /** 0 基行号，与 LSP Position 一致。 */
  line: number;
  /** 0 基列号，与 LSP Position 一致。 */
  character: number;
  includeDeclaration?: boolean;
}

export interface LanguageFormatQuery {
  uri?: string;
  project?: string;
  module?: string;
  code?: string;
  options?: Record<string, unknown>;
  /** 0 基、闭区间行范围，与 LSP Range 语义一致。 */
  range?: { startLine: number; endLine: number };
}

export interface LanguageFormatResult {
  uri?: string;
  code: string;
  changed?: boolean;
}

export interface LanguageDiagnosticItem {
  uri: string;
  project?: string;
  module?: string;
  line: number;
  character: number;
  endLine: number;
  endCharacter: number;
  severity: 'error' | 'warning' | 'information' | 'hint';
  code?: string | number;
  source?: string;
  message: string;
}

export interface VbaLanguageProvider {
  getProjectTree?(): Promise<LanguageProjectTree> | LanguageProjectTree;
  getDiagnostics?(query?: LanguageDiagnosticsQuery): Promise<unknown> | unknown;
  getSymbols?(query: string, project?: string): Promise<unknown> | unknown;
  getReferences?(query: LanguageReferencesQuery): Promise<unknown> | unknown;
  formatCode?(query: LanguageFormatQuery): Promise<LanguageFormatResult | string> | LanguageFormatResult | string;
}

export interface McpServerInfo {
  name: string;
  version: string;
  enabled: boolean;
  running: boolean;
  url?: string;
  tools?: string[];
  resources?: string[];
}

export interface McpInfoProvider {
  getServerInfo(): Promise<McpServerInfo> | McpServerInfo;
}

export interface VbadminxApi {
  readonly apiVersion: '1.0';
  /** 向后兼容：模型 provider 与语言客户端。 */
  readonly provider: GoProvider;
  readonly client: LanguageClient;
  readonly vbe: {
    getStatus(): VbeStatus;
    connect(options?: VbeConnectOptions): Promise<VbeConnectResult>;
    disconnect(): Promise<void>;
    listProjects(): Promise<VbeProjectInfo[]>;
    getComponentCode(project: string, component: string): Promise<VbeComponentCodeResult>;
    setComponentCode(project: string, component: string, code: string): Promise<{ codeHash: string }>;
    addComponent(project: string, kind: VbeComponentKind, name?: string): Promise<VbeComponentInfo>;
    removeComponent(project: string, component: string): Promise<void>;
    renameComponent(project: string, oldName: string, newName: string): Promise<void>;
    runMacro(project: string, component: string, procedure: string, args?: unknown[]): Promise<VbeMacroResult>;
    evalImmediate(project: string, expression: string): Promise<VbeImmediateResult>;
    onDidChangeState(listener: (state: VbeStatus) => void): { dispose(): void };
    onDidChangeProjects(listener: (projects: VbeProjectInfo[]) => void): { dispose(): void };
  };
  readonly sync: {
    getMappings(): Promise<VbeSyncMapping[]>;
    getConflicts(): Promise<VbeSyncConflict[]>;
    syncNow(project?: string, component?: string): Promise<VbeSyncResult>;
    pullAll(project?: string): Promise<VbeSyncResult>;
    pushAll(project?: string): Promise<VbeSyncResult>;
    onDidSync(listener: (event: VbeSyncEvent) => void): { dispose(): void };
  };
  readonly debug: {
    startDebugging(options: VbeDebugStartOptions): Promise<VbeDebugStartResult>;
    stopDebugging(): Promise<void>;
    evaluateImmediate(expression: string, project?: string): Promise<VbeImmediateResult>;
  };
  readonly forms: {
    getFormDesign(project: string, component: string): Promise<VbeFormDesignerSnapshot | FormDesign>;
    openFormDesigner(project: string, component: string): Promise<void>;
    updateFormControl(
      project: string,
      component: string,
      controlName: string,
      properties: Record<string, unknown>,
    ): Promise<VbeFormDesignerSnapshot | FormDesign>;
  };
  readonly language: {
    getProjectTree(): Promise<LanguageProjectTree>;
    getDiagnostics(query?: LanguageDiagnosticsQuery): Promise<unknown>;
    getSymbols(query: string, project?: string): Promise<unknown>;
    getReferences(query: LanguageReferencesQuery): Promise<unknown>;
    formatCode(query: LanguageFormatQuery | string): Promise<LanguageFormatResult>;
  };
  readonly mcp: {
    getServerInfo(): Promise<McpServerInfo>;
  };
}

export interface VbadminxApiDeps {
  provider: GoProvider;
  client: LanguageClient;
  vbe?: VbeBridgeTransport;
  /** `vbe` 的显式别名，便于接入方区分 transport 与服务。 */
  vbeTransport?: VbeBridgeTransport;
  sync?: VbeSyncProvider;
  debug?: VbeDebugProvider;
  forms?: VbeFormsProvider;
  language?: VbaLanguageProvider;
  mcp?: McpInfoProvider;
  openFormDesigner?: (project: string, component: string) => Promise<void> | void;
  getMcpServerInfo?: () => Promise<McpServerInfo> | McpServerInfo;
}

type VscodeModule = typeof import('vscode');
let cachedVscode: VscodeModule | undefined | null = null;

function tryRequireVscode(): VscodeModule | undefined {
  if (cachedVscode !== null) { return cachedVscode ?? undefined; }
  try {
    // 静态导入 vscode 会让纯 Node 测试无法加载本模块；这里仅在回退路径按需加载。
    cachedVscode = require('vscode') as VscodeModule;
  } catch {
    cachedVscode = undefined;
  }
  return cachedVscode;
}

function errorMessage(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}

function emitSafely<T>(listeners: Set<(value: T) => void>, value: T): void {
  for (const listener of [...listeners]) {
    try { listener(value); } catch { /* 监听器错误不能中断 API 调用 */ }
  }
}

function subscribe<T>(listeners: Set<(value: T) => void>, listener: (value: T) => void): { dispose(): void } {
  listeners.add(listener);
  return { dispose: () => { listeners.delete(listener); } };
}

function severityName(severity: number): LanguageDiagnosticItem['severity'] {
  if (severity === 0) { return 'error'; }
  if (severity === 1) { return 'warning'; }
  if (severity === 2) { return 'information'; }
  return 'hint';
}

function diagnosticCode(code: unknown): string | number | undefined {
  if (typeof code === 'string' || typeof code === 'number') { return code; }
  if (code && typeof code === 'object' && 'value' in code) {
    const value = (code as { value?: unknown }).value;
    if (typeof value === 'string' || typeof value === 'number') { return value; }
  }
  return undefined;
}

function toFormatOptions(raw: Record<string, unknown> | undefined): FormatOptions {
  const options: FormatOptions = {};
  if (!raw) { return options; }
  if (typeof raw.tabSize === 'number' && Number.isFinite(raw.tabSize)) { options.tabSize = raw.tabSize; }
  if (typeof raw.insertSpaces === 'boolean') { options.insertSpaces = raw.insertSpaces; }
  if (typeof raw.keywordCase === 'boolean') { options.keywordCase = raw.keywordCase; }
  if (typeof raw.lineWrap === 'boolean') { options.lineWrap = raw.lineWrap; }
  if (typeof raw.reorderDeclarations === 'boolean') { options.reorderDeclarations = raw.reorderDeclarations; }
  if (typeof raw.formatDesign === 'boolean') { options.formatDesign = raw.formatDesign; }
  return options;
}

function asRecord(value: unknown): Record<string, unknown> | undefined {
  return value !== null && typeof value === 'object' && !Array.isArray(value)
    ? value as Record<string, unknown>
    : undefined;
}

const PROJECT_TREE_KINDS = new Set<string>(['standard', 'class', 'document', 'form']);

function normalizeProjectModuleKind(value: unknown, uri: string, name: string): VbeComponentKind {
  if (typeof value === 'string' && PROJECT_TREE_KINDS.has(value)) { return value as VbeComponentKind; }
  const target = (uri || name).toLowerCase().split(/[?#]/)[0] ?? '';
  if (target.endsWith('.frm')) { return 'form'; }
  if (target.endsWith('.cls')) { return 'class'; }
  return 'standard';
}

function relativeProjectModulePath(root: string, uri: string, name: string): string {
  if (uri) {
    if (/^file:/i.test(uri)) {
      try {
        const fsPath = fileURLToPath(uri);
        if (root) {
          const relative = path.relative(root, fsPath);
          if (relative && !relative.startsWith('..') && !path.isAbsolute(relative)) {
            return relative.replaceAll('\\', '/');
          }
        }
        return path.basename(fsPath);
      } catch { /* 回退到 URL 路径解析 */ }
      try {
        const urlPath = decodeURIComponent(new URL(uri).pathname).replace(/^\/([A-Za-z]:)/, '$1');
        const normalizedUrl = urlPath.replaceAll('\\', '/');
        const normalizedRoot = root.replaceAll('\\', '/').replace(/\/+$/, '');
        if (normalizedRoot && normalizedUrl.toLowerCase().startsWith(`${normalizedRoot.toLowerCase()}/`)) {
          return normalizedUrl.slice(normalizedRoot.length + 1);
        }
        const last = normalizedUrl.split('/').filter(Boolean).pop();
        if (last) { return last; }
      } catch { /* 回退到模块名 */ }
    }
    if (/^vbe:/i.test(uri)) {
      try {
        const parsed = new URL(uri);
        const last = parsed.pathname.split('/').filter(Boolean).pop();
        if (last) { return decodeURIComponent(last); }
      } catch { /* 回退到模块名 */ }
    }
  }
  return name;
}

function mapLanguageProjectTree(response: unknown): LanguageProjectTree {
  const record = asRecord(response);
  const rawProjects = record?.projects;
  if (!Array.isArray(rawProjects)) { throw new Error('vba/projectTree 响应缺少 projects 数组。'); }
  const projects: LanguageProjectTreeProject[] = rawProjects.map(rawProject => {
    const project = asRecord(rawProject) ?? {};
    const name = typeof project.name === 'string' ? project.name : '';
    const root = typeof project.root === 'string' ? project.root : '';
    const errors = Array.isArray(project.errors)
      ? project.errors.filter((item): item is string => typeof item === 'string')
      : [];
    const rawModules: unknown[] = Array.isArray(project.components)
      ? project.components
      : Array.isArray(project.modules) ? project.modules : [];
    const modules: LanguageProjectTreeModule[] = rawModules.map(rawModule => {
      const component = asRecord(rawModule) ?? {};
      const moduleName = typeof component.name === 'string' ? component.name : '';
      const uri = typeof component.uri === 'string' ? component.uri : '';
      const kind = normalizeProjectModuleKind(component.kind, uri, moduleName);
      const relativePath = typeof component.relativePath === 'string' && component.relativePath.trim()
        ? component.relativePath
        : relativeProjectModulePath(root, uri, moduleName);
      const module: LanguageProjectTreeModule = { name: moduleName, kind, uri, relativePath };
      if (typeof component.sheetName === 'string' && component.sheetName.trim()) {
        module.sheetName = component.sheetName;
      }
      if (typeof component.lineCount === 'number' && Number.isFinite(component.lineCount)) {
        module.lineCount = component.lineCount;
      }
      return module;
    });
    const mapped: LanguageProjectTreeProject = { name, root, modules, errors };
    const config = asRecord(project.config);
    if (config) { mapped.config = config; }
    return mapped;
  });
  return { projects };
}

export function createVbadminxApi(deps: VbadminxApiDeps): VbadminxApi {
  const transport = deps.vbe ?? deps.vbeTransport;

  const state: VbeStatus = { status: 'disconnected', connected: false, projects: [] };
  const stateListeners = new Set<(value: VbeStatus) => void>();
  const projectListeners = new Set<(value: VbeProjectInfo[]) => void>();
  const syncListeners = new Set<(value: VbeSyncEvent) => void>();

  const snapshot = (): VbeStatus => ({ ...state, projects: [...state.projects] });

  const emitState = (): void => { emitSafely(stateListeners, snapshot()); };

  const applyProjects = (projects: VbeProjectInfo[], force = false): void => {
    const changed = JSON.stringify(state.projects) !== JSON.stringify(projects);
    state.projects = [...projects];
    if (changed || force) { emitSafely(projectListeners, [...state.projects]); }
  };

  const applyConnectResult = (result: VbeConnectResult): void => {
    state.status = 'connected';
    state.connected = true;
    state.hostApp = result.hostApp;
    state.hostVersion = result.hostVersion;
    state.pid = result.pid;
    state.message = result.message;
    applyProjects(result.projects, true);
    emitState();
  };

  const setDisconnected = (reason?: string): void => {
    state.status = 'disconnected';
    state.connected = false;
    state.hostApp = undefined;
    state.hostVersion = undefined;
    state.pid = undefined;
    state.message = reason;
    applyProjects([], true);
    emitState();
  };

  if (transport) {
    try {
      transport.onEvent((event: VbeBridgeEvent) => {
        if (event.type === 'connected') {
          applyConnectResult(event.result);
        } else if (event.type === 'disconnected') {
          setDisconnected(event.reason);
        } else if (event.type === 'changes') {
          applyProjects(event.projects);
        } else if (event.type === 'error') {
          state.status = 'error';
          state.connected = false;
          state.message = event.message;
          emitState();
        }
      });
    } catch { /* 事件订阅失败不影响其余 API 方法 */ }
  }

  const requireTransport = (): VbeBridgeTransport => {
    if (!transport) { throw new Error('VBE 桥接服务未配置。'); }
    return transport;
  };

  const refreshProjects = async (): Promise<void> => {
    if (!transport) { return; }
    try {
      const projects = await transport.listProjects();
      applyProjects(projects);
    } catch { /* 结构变化后的刷新失败不覆盖操作结果 */ }
  };

  // ---- sync ----
  if (deps.sync?.onDidSync) {
    try {
      deps.sync.onDidSync(event => { emitSafely(syncListeners, { ...event, at: event.at ?? Date.now() }); });
    } catch { /* 忽略订阅失败 */ }
  }

  const runSyncAction = async (
    action: 'syncNow' | 'pullAll' | 'pushAll',
    project: string | undefined,
    component: string | undefined,
    actionFn: (() => Promise<VbeSyncResult> | VbeSyncResult) | undefined,
  ): Promise<VbeSyncResult> => {
    if (!actionFn) { throw new Error('VBE 同步服务未配置。'); }
    try {
      const result = await actionFn();
      emitSafely(syncListeners, { type: action, project, component, result, at: Date.now() });
      return result;
    } catch (error) {
      emitSafely(syncListeners, { type: 'error', project, component, message: errorMessage(error), at: Date.now() });
      throw error;
    }
  };

  // ---- language ----
  const getProjectTree = async (): Promise<LanguageProjectTree> => {
    if (deps.language?.getProjectTree) { return await deps.language.getProjectTree(); }
    try {
      const tree = await deps.client.sendRequest<unknown>('vba/projectTree');
      return mapLanguageProjectTree(tree);
    } catch {
      const status = await deps.client.sendRequest<{
        projects?: Array<{ name?: string; root?: string; errors?: string[] }>;
      }>('vba/projectStatus');
      return {
        projects: (status?.projects ?? []).map(project => ({
          name: project.name ?? '',
          root: project.root ?? '',
          errors: project.errors ?? [],
          modules: [],
        })),
      };
    }
  };

  const getDiagnostics = async (query?: LanguageDiagnosticsQuery): Promise<unknown> => {
    if (deps.language?.getDiagnostics) { return await deps.language.getDiagnostics(query); }
    const vs = tryRequireVscode();
    if (!vs) { throw new Error('VBA 诊断查询需要语言服务提供器或 VS Code 环境。'); }
    const uriFilter = query?.module?.toLowerCase();
    let projectUris: Set<string> | undefined;
    if (query?.project) {
      try {
        const tree = await getProjectTree();
        const names = new Set(tree.projects
          .filter(project => project.name.toLowerCase() === query.project!.toLowerCase() || project.root.toLowerCase() === query.project!.toLowerCase())
          .flatMap(project => project.modules.map(module => module.uri)));
        if (names.size) { projectUris = names; }
      } catch { /* 回退为不过滤工程 */ }
    }
    const items: LanguageDiagnosticItem[] = [];
    for (const [uri, diagnostics] of vs.languages.getDiagnostics()) {
      if (!/\.(bas|cls|frm)$/i.test(uri.path)) { continue; }
      if (projectUris && !projectUris.has(uri.toString())) { continue; }
      if (uriFilter && !uri.path.toLowerCase().includes(uriFilter)) { continue; }
      for (const diagnostic of diagnostics) {
        const item: LanguageDiagnosticItem = {
          uri: uri.toString(),
          line: diagnostic.range.start.line + 1,
          character: diagnostic.range.start.character + 1,
          endLine: diagnostic.range.end.line + 1,
          endCharacter: diagnostic.range.end.character + 1,
          severity: severityName(diagnostic.severity),
          source: diagnostic.source,
          message: diagnostic.message,
        };
        const code = diagnosticCode(diagnostic.code);
        if (code !== undefined) { item.code = code; }
        items.push(item);
      }
    }
    return items;
  };

  const getSymbols = async (query: string, project?: string): Promise<unknown> => {
    if (deps.language?.getSymbols) { return await deps.language.getSymbols(query, project); }
    const symbols = await deps.client.sendRequest<unknown[]>('workspace/symbol', { query });
    if (!project) { return symbols; }
    try {
      const tree = await getProjectTree();
      const uris = new Set(tree.projects
        .filter(item => item.name.toLowerCase() === project.toLowerCase())
        .flatMap(item => item.modules.map(module => module.uri)));
      if (!uris.size) { return symbols; }
      return symbols.filter(symbol => {
        const location = (symbol as { location?: { uri?: string } }).location;
        return !!location?.uri && uris.has(location.uri);
      });
    } catch { return symbols; }
  };

  const getReferences = async (query: LanguageReferencesQuery): Promise<unknown> => {
    if (deps.language?.getReferences) { return await deps.language.getReferences(query); }
    return deps.client.sendRequest('textDocument/references', {
      textDocument: { uri: query.uri },
      position: { line: query.line, character: query.character },
      context: { includeDeclaration: query.includeDeclaration !== false },
    });
  };

  const formatCode = async (input: LanguageFormatQuery | string): Promise<LanguageFormatResult> => {
    const query: LanguageFormatQuery = typeof input === 'string' ? { code: input } : (input ?? {});
    if (deps.language?.formatCode) {
      const result = await deps.language.formatCode(query);
      return typeof result === 'string' ? { code: result } : result;
    }
    const options = toFormatOptions(query.options);
    const lineRange = query.range ? { start: query.range.startLine, end: query.range.endLine } : undefined;
    if (query.code !== undefined) {
      return { code: formatVba(query.code, options, lineRange) };
    }
    let uri = query.uri;
    if (!uri && query.module) {
      const tree = await getProjectTree();
      const matches = tree.projects
        .filter(project => !query.project || project.name.toLowerCase() === query.project.toLowerCase() || project.root.toLowerCase() === query.project.toLowerCase())
        .flatMap(project => project.modules)
        .filter(module => module.name.toLowerCase() === query.module!.toLowerCase()
          || module.relativePath.toLowerCase() === query.module!.replaceAll('\\', '/').toLowerCase());
      if (!matches.length) { throw new Error(`找不到模块：${query.module}。`); }
      if (matches.length > 1) { throw new Error(`模块 ${query.module} 不唯一，请指定 project 或 uri。`); }
      uri = matches[0]!.uri;
    }
    if (!uri) { throw new Error('formatCode 需要 code、uri 或 module。'); }
    let original: string;
    if (/^file:/i.test(uri)) {
      original = await fs.readFile(fileURLToPath(uri), 'utf8');
    } else {
      const vs = tryRequireVscode();
      if (!vs) { throw new Error('无法读取非 file URI：需要 VS Code 环境。'); }
      original = (await vs.workspace.openTextDocument(vs.Uri.parse(uri))).getText();
    }
    const code = formatVba(original, options, lineRange);
    return { uri, code, changed: code !== original };
  };

  const vbeApi: VbadminxApi['vbe'] = {
    getStatus: () => snapshot(),
    connect: async options => {
      const t = requireTransport();
      state.status = 'connecting';
      state.connected = false;
      state.message = undefined;
      emitState();
      try {
        const result = await t.connect(options);
        applyConnectResult(result);
        return result;
      } catch (error) {
        state.status = 'error';
        state.connected = false;
        state.message = errorMessage(error);
        emitState();
        throw error;
      }
    },
    disconnect: async () => {
      if (!transport) { setDisconnected(); return; }
      try {
        await transport.disconnect();
      } finally {
        setDisconnected();
      }
    },
    listProjects: async () => {
      if (!transport) { return [...state.projects]; }
      const projects = await transport.listProjects();
      applyProjects(projects);
      return projects;
    },
    getComponentCode: async (project, component) => requireTransport().getComponentCode(project, component),
    setComponentCode: async (project, component, code) => {
      const result = await requireTransport().setComponentCode(project, component, code);
      return { codeHash: result.codeHash };
    },
    addComponent: async (project, kind, name) => {
      const result = await requireTransport().addComponent(project, kind, name);
      await refreshProjects();
      return result;
    },
    removeComponent: async (project, component) => {
      await requireTransport().removeComponent(project, component);
      await refreshProjects();
    },
    renameComponent: async (project, oldName, newName) => {
      await requireTransport().renameComponent(project, oldName, newName);
      await refreshProjects();
    },
    runMacro: async (project, component, procedure, args) => requireTransport().runMacro(project, component, procedure, args),
    evalImmediate: async (project, expression) => requireTransport().evalImmediate(project, expression),
    onDidChangeState: listener => subscribe(stateListeners, listener),
    onDidChangeProjects: listener => subscribe(projectListeners, listener),
  };

  const syncApi: VbadminxApi['sync'] = {
    getMappings: async () => deps.sync ? await deps.sync.getMappings() : [],
    getConflicts: async () => deps.sync ? await deps.sync.getConflicts() : [],
    syncNow: (project, component) => runSyncAction('syncNow', project, component, deps.sync?.syncNow ? () => deps.sync!.syncNow!(project, component) : undefined),
    pullAll: project => runSyncAction('pullAll', project, undefined, deps.sync?.pullAll ? () => deps.sync!.pullAll!(project) : undefined),
    pushAll: project => runSyncAction('pushAll', project, undefined, deps.sync?.pushAll ? () => deps.sync!.pushAll!(project) : undefined),
    onDidSync: listener => subscribe(syncListeners, listener),
  };

  const debugApi: VbadminxApi['debug'] = {
    startDebugging: async options => {
      if (!deps.debug?.startDebugging) { throw new Error('VBE 调试服务未配置。'); }
      return await deps.debug.startDebugging(options);
    },
    stopDebugging: async () => {
      if (deps.debug?.stopDebugging) { await deps.debug.stopDebugging(); }
    },
    evaluateImmediate: async (expression, project) => {
      if (deps.debug?.evaluateImmediate) { return await deps.debug.evaluateImmediate(expression, project); }
      if (transport && project) { return await transport.evalImmediate(project, expression); }
      throw new Error('VBE 调试服务未配置。');
    },
  };

  const formsApi: VbadminxApi['forms'] = {
    getFormDesign: async (project, component) => {
      if (deps.forms?.getFormDesign) { return await deps.forms.getFormDesign(project, component); }
      if (transport) { return await transport.getFormDesigner(project, component); }
      throw new Error('VBE 窗体设计服务未配置。');
    },
    openFormDesigner: async (project, component) => {
      const opener = deps.openFormDesigner ?? deps.forms?.openFormDesigner;
      if (opener) { await opener(project, component); return; }
      const vs = tryRequireVscode();
      if (vs && typeof vs.commands?.executeCommand === 'function') {
        await vs.commands.executeCommand('vbadminx.openFormDesigner', project, component);
        return;
      }
      throw new Error('VBE 窗体设计器未配置。');
    },
    updateFormControl: async (project, component, controlName, properties) => {
      if (deps.forms?.updateFormControl) { return await deps.forms.updateFormControl(project, component, controlName, properties); }
      if (transport) { return await transport.setFormControl(project, component, controlName, properties); }
      throw new Error('VBE 窗体设计服务未配置。');
    },
  };

  const languageApi: VbadminxApi['language'] = {
    getProjectTree,
    getDiagnostics,
    getSymbols,
    getReferences,
    formatCode,
  };

  const mcpApi: VbadminxApi['mcp'] = {
    getServerInfo: async () => {
      if (deps.mcp) { return await deps.mcp.getServerInfo(); }
      if (deps.getMcpServerInfo) { return await deps.getMcpServerInfo(); }
      return {
        name: MCP_SERVER_NAME,
        version: MCP_SERVER_VERSION,
        enabled: false,
        running: false,
        tools: MCP_TOOLS.map(tool => tool.name),
        resources: ['vba://projects', 'vba://module/{project}/{name}'],
      };
    },
  };

  return {
    apiVersion: VBADMINX_API_VERSION,
    provider: deps.provider,
    client: deps.client,
    vbe: vbeApi,
    sync: syncApi,
    debug: debugApi,
    forms: formsApi,
    language: languageApi,
    mcp: mcpApi,
  };
}
