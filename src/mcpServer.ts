import { promises as fs } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import type { Diagnostic } from 'vscode-languageserver/node';
import { canonicalUri, ProjectStore, type Project } from './language/project';
import { VbaService } from './language/service';
import { formatVba, type FormatOptions } from './language/formatter';
import type { ParsedModule } from './language/model';
import { parseFormDesign } from './formDesign';
import { inferFormDesignFromCode } from './formInfer';
import { computeVbeHash } from './vbe/types';
import {
  JsonRpcErrorCode,
  McpRouter,
  MCP_SERVER_NAME,
  MCP_SERVER_VERSION,
  symbolKindName,
  updateControlInFormText,
  type JsonRpcId,
  type JsonRpcResponse,
  type McpDiagnosticItem,
  type McpDiagnosticsResult,
  type McpFormDesignResult,
  type McpModuleFormatResult,
  type McpModuleReadResult,
  type McpModuleWriteResult,
  type McpProjectModule,
  type McpProjectTreeResult,
  type McpReferenceItem,
  type McpReferencesResult,
  type McpSymbolItem,
  type McpSymbolSearchResult,
  type McpToolBackend,
} from './mcpBridge';

const MAX_DIAGNOSTICS = 1000;

function errorMessage(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}

function pathKey(value: string): string {
  const resolved = path.resolve(value);
  return process.platform === 'win32' ? resolved.toLowerCase() : resolved;
}

function relativeModulePath(project: Project, uri: string): string {
  try { return path.relative(project.root, fileURLToPath(uri)).replaceAll('\\', '/'); }
  catch { return uri; }
}

function findStandaloneProject(store: ProjectStore, query: string): Project {
  const wanted = query.trim().toLowerCase();
  const found = store.projects.find(project =>
    project.name.toLowerCase() === wanted
    || pathKey(project.root) === pathKey(query)
    || path.basename(project.root).toLowerCase() === wanted);
  if (!found) { throw new Error(`找不到工程：${query}。`); }
  return found;
}

function findStandaloneModule(
  store: ProjectStore,
  args: { project?: string; module: string },
): { project: Project; module: ParsedModule } {
  let projects = store.projects;
  if (args.project !== undefined && args.project.trim() !== '') {
    projects = [findStandaloneProject(store, args.project)];
  }
  const target = args.module.trim();
  const uriTarget = /^file:/i.test(target) ? canonicalUri(target) : /^vbe:/i.test(target) ? target : undefined;
  const normalizedTarget = target.replaceAll('\\', '/').toLowerCase();
  const matches: Array<{ project: Project; module: ParsedModule }> = [];
  for (const project of projects) {
    for (const module of store.modules.values()) {
      if (store.projectFor(module.uri) !== project) { continue; }
      const relative = relativeModulePath(project, module.uri);
      const base = path.posix.basename(relative).toLowerCase();
      const stem = base.replace(/\.(bas|cls|frm)$/i, '');
      const matched = (uriTarget !== undefined && canonicalUri(module.uri) === uriTarget)
        || relative.toLowerCase() === normalizedTarget
        || base === normalizedTarget
        || stem === normalizedTarget
        || module.name.toLowerCase() === normalizedTarget;
      if (matched) { matches.push({ project, module }); }
    }
  }
  const unique = [...new Map(matches.map(item => [`${item.project.root}:${item.module.uri}`, item])).values()];
  if (!unique.length) { throw new Error(`找不到模块：${args.module}。`); }
  if (unique.length > 1) {
    throw new Error(`模块 ${args.module} 不唯一：${unique.map(item => `${item.project.name}/${relativeModulePath(item.project, item.module.uri)}`).join(', ')}。请指定 project。`);
  }
  return unique[0]!;
}

function lspSeverityName(severity: number | undefined): McpDiagnosticItem['severity'] {
  if (severity === 1) { return 'error'; }
  if (severity === 2) { return 'warning'; }
  if (severity === 3) { return 'information'; }
  return 'hint';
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

export class StandaloneMcpBackend implements McpToolBackend {
  readonly root: string;
  private store: ProjectStore;
  private queue: Promise<unknown> = Promise.resolve();

  constructor(root: string) {
    this.root = path.resolve(root);
    this.store = new ProjectStore([this.root]);
  }

  private withStore<T>(action: (store: ProjectStore) => Promise<T> | T): Promise<T> {
    const run = this.queue.then(async () => {
      const stat = await fs.stat(this.root).catch(() => undefined);
      if (!stat || !stat.isDirectory()) { throw new Error(`工作区目录不存在：${this.root}。`); }
      const store = new ProjectStore([this.root]);
      await store.initialize();
      this.store = store;
      return await action(store);
    });
    this.queue = run.then(() => undefined, () => undefined);
    return run;
  }

  async getProjectTree(projectFilter?: string): Promise<McpProjectTreeResult> {
    return this.withStore(store => {
      let projects = store.projects;
      if (projectFilter !== undefined && projectFilter.trim() !== '') {
        projects = [findStandaloneProject(store, projectFilter)];
      }
      return {
        projects: projects.map(project => {
          const modules: McpProjectModule[] = [];
          for (const module of store.modules.values()) {
            if (store.projectFor(module.uri) !== project) { continue; }
            modules.push({
              name: module.name,
              kind: module.kind,
              uri: module.uri,
              relativePath: relativeModulePath(project, module.uri),
              lineCount: module.lines.length,
            });
          }
          modules.sort((a, b) => a.relativePath.localeCompare(b.relativePath));
          return {
            name: project.name,
            root: project.root,
            errors: [...project.errors],
            config: project.config as unknown as Record<string, unknown>,
            modules,
          };
        }),
      };
    });
  }

  async readModule(args: { project?: string; module: string }): Promise<McpModuleReadResult> {
    return this.withStore(async store => {
      const { project, module } = findStandaloneModule(store, args);
      let code = module.text;
      try { code = await fs.readFile(fileURLToPath(module.uri), 'utf8'); } catch { /* 回退到已解析文本 */ }
      return {
        project: project.name,
        name: module.name,
        kind: module.kind,
        uri: module.uri,
        relativePath: relativeModulePath(project, module.uri),
        code,
        lineCount: code.split(/\r?\n/).length,
      };
    });
  }

  async writeModule(args: { project?: string; module: string; code: string }): Promise<McpModuleWriteResult> {
    return this.withStore(async store => {
      const { project, module } = findStandaloneModule(store, args);
      const filePath = fileURLToPath(module.uri);
      let before = '';
      try { before = await fs.readFile(filePath, 'utf8'); } catch { /* 新写入 */ }
      await fs.writeFile(filePath, args.code, 'utf8');
      return {
        project: project.name,
        name: module.name,
        uri: module.uri,
        codeHash: computeVbeHash(args.code),
        bytes: Buffer.byteLength(args.code, 'utf8'),
        changed: before !== args.code,
      };
    });
  }

  async formatModule(args: { project?: string; module: string; options?: Record<string, unknown>; write?: boolean }): Promise<McpModuleFormatResult> {
    return this.withStore(async store => {
      const { project, module } = findStandaloneModule(store, args);
      const filePath = fileURLToPath(module.uri);
      let original = module.text;
      try { original = await fs.readFile(filePath, 'utf8'); } catch { /* 回退到已解析文本 */ }
      const formatted = formatVba(original, toFormatOptions(args.options));
      const changed = formatted !== original;
      let written = false;
      if (args.write === true && changed) {
        await fs.writeFile(filePath, formatted, 'utf8');
        written = true;
      }
      return {
        project: project.name,
        module: module.name,
        uri: module.uri,
        code: formatted,
        changed,
        written,
      };
    });
  }

  async getDiagnostics(args: { project?: string; module?: string }): Promise<McpDiagnosticsResult> {
    return this.withStore(store => {
      const services = new Map<string, VbaService>();
      const serviceFor = (module: ParsedModule): VbaService => {
        const key = store.projectFor(module.uri)?.root ?? module.uri;
        let service = services.get(key);
        if (!service) {
          service = new VbaService(store.context(module.uri));
          services.set(key, service);
        }
        return service;
      };
      let projects = store.projects;
      if (args.project !== undefined && args.project.trim() !== '') {
        projects = [findStandaloneProject(store, args.project)];
      }
      let moduleFilterUri: string | undefined;
      if (args.module !== undefined && args.module.trim() !== '') {
        moduleFilterUri = findStandaloneModule(store, { project: args.project, module: args.module }).module.uri;
      }
      const items: McpDiagnosticItem[] = [];
      for (const project of projects) {
        for (const module of store.modules.values()) {
          if (store.projectFor(module.uri) !== project) { continue; }
          if (moduleFilterUri && module.uri !== moduleFilterUri) { continue; }
          const diagnostics: Diagnostic[] = [
            ...module.diagnostics,
            ...store.projectDiagnostics(module.uri),
          ];
          if (!store.invalidFiles.has(module.uri)) {
            diagnostics.push(...serviceFor(module).diagnostics(module));
          }
          for (const diagnostic of diagnostics) {
            const item: McpDiagnosticItem = {
              uri: module.uri,
              project: project.name,
              module: module.name,
              line: diagnostic.range.start.line + 1,
              character: diagnostic.range.start.character + 1,
              endLine: diagnostic.range.end.line + 1,
              endCharacter: diagnostic.range.end.character + 1,
              severity: lspSeverityName(diagnostic.severity),
              message: diagnostic.message,
            };
            if (typeof diagnostic.code === 'string' || typeof diagnostic.code === 'number') { item.code = diagnostic.code; }
            if (diagnostic.source !== undefined) { item.source = diagnostic.source; }
            items.push(item);
          }
        }
      }
      const truncated = items.length > MAX_DIAGNOSTICS;
      return {
        diagnostics: truncated ? items.slice(0, MAX_DIAGNOSTICS) : items,
        total: items.length,
        truncated,
      };
    });
  }

  async searchSymbols(args: { query: string; project?: string; limit?: number }): Promise<McpSymbolSearchResult> {
    return this.withStore(store => {
      const limit = Math.min(Math.max(Math.trunc(args.limit ?? 100), 1), 500);
      let projects = store.projects;
      if (args.project !== undefined && args.project.trim() !== '') {
        projects = [findStandaloneProject(store, args.project)];
      }
      const symbols: McpSymbolItem[] = [];
      for (const project of projects) {
        const modules = [...store.modules.values()].filter(module => store.projectFor(module.uri) === project);
        if (!modules.length) { continue; }
        const service = new VbaService(store.context(modules[0]!.uri));
        const found = service.workspaceSymbols(args.query);
        for (const info of found) {
          const item: McpSymbolItem = {
            name: info.name,
            kind: symbolKindName(info.kind),
            kindNumber: info.kind,
            uri: info.location.uri,
            project: project.name,
            line: info.location.range.start.line + 1,
            character: info.location.range.start.character + 1,
          };
          if (info.containerName) { item.containerName = info.containerName; }
          symbols.push(item);
        }
      }
      symbols.sort((a, b) => a.name.localeCompare(b.name) || a.uri.localeCompare(b.uri) || a.line - b.line);
      return {
        query: args.query,
        symbols: symbols.slice(0, limit),
        total: symbols.length,
        truncated: symbols.length > limit,
      };
    });
  }

  async findReferences(args: { uri: string; line: number; character: number; includeDeclaration?: boolean }): Promise<McpReferencesResult> {
    return this.withStore(store => {
      if (!Number.isInteger(args.line) || args.line < 0 || !Number.isInteger(args.character) || args.character < 0) {
        throw new Error('line 和 character 必须是非负整数。');
      }
      const moduleUri = /^file:/i.test(args.uri) ? canonicalUri(args.uri) : args.uri;
      const module = store.modules.get(moduleUri) ?? store.modules.get(args.uri);
      if (!module) { throw new Error(`找不到模块：${args.uri}。`); }
      const service = new VbaService(store.context(module.uri));
      const token = service.tokenAt(module, { line: args.line, character: args.character });
      if (!token) { throw new Error(`位置 ${args.line + 1}:${args.character + 1} 处没有可解析的标识符。`); }
      const symbol = service.resolve(module, token);
      if (!symbol) { throw new Error(`无法解析该位置的符号：${token.text}。`); }
      const locations = service.references(symbol, args.includeDeclaration !== false);
      const references: McpReferenceItem[] = locations.map(location => {
        const targetProject = store.projectFor(location.uri);
        const targetModule = store.modules.get(canonicalUri(location.uri));
        const item: McpReferenceItem = {
          uri: location.uri,
          line: location.range.start.line + 1,
          character: location.range.start.character + 1,
          endLine: location.range.end.line + 1,
          endCharacter: location.range.end.character + 1,
        };
        if (targetProject) { item.project = targetProject.name; }
        if (targetModule) { item.module = targetModule.name; }
        if (location.uri === symbol.uri
          && location.range.start.line === symbol.selectionRange.start.line
          && location.range.start.character === symbol.selectionRange.start.character) {
          item.isDeclaration = true;
        }
        return item;
      });
      return {
        symbol: { name: symbol.name, kind: symbol.kind, uri: symbol.uri },
        references,
        total: references.length,
      };
    });
  }

  async runMacro(): Promise<unknown> {
    throw new Error('离线 MCP 模式未连接 VBE，不能运行宏。请在 VS Code 扩展宿主中通过桥接使用 vba_run_macro。');
  }

  async evaluateImmediate(): Promise<unknown> {
    throw new Error('离线 MCP 模式未连接 VBE，不能计算立即窗口表达式。请在 VS Code 扩展宿主中通过桥接使用 vba_evaluate_immediate。');
  }

  async getFormDesign(args: { project?: string; module: string }): Promise<McpFormDesignResult> {
    return this.withStore(async store => {
      const { project, module } = findStandaloneModule(store, args);
      const filePath = fileURLToPath(module.uri);
      let source = module.text;
      try { source = await fs.readFile(filePath, 'utf8'); } catch { /* 回退到已解析文本 */ }
      let design = parseFormDesign(source);
      let inferred = false;
      if (!design.root) {
        const candidate = inferFormDesignFromCode(source, module.name);
        if (candidate.root) { design = candidate; inferred = true; }
      }
      return {
        project: project.name,
        module: module.name,
        kind: module.kind,
        uri: module.uri,
        design,
        inferred,
      };
    });
  }

  async updateFormControl(args: { project?: string; module: string; controlName: string; properties: Record<string, unknown> }): Promise<unknown> {
    return this.withStore(async store => {
      const { project, module } = findStandaloneModule(store, args);
      const filePath = fileURLToPath(module.uri);
      let source = module.text;
      try { source = await fs.readFile(filePath, 'utf8'); } catch { /* 回退到已解析文本 */ }
      const result = updateControlInFormText(source, args.controlName, args.properties);
      const updated = result.code !== source;
      if (updated) { await fs.writeFile(filePath, result.code, 'utf8'); }
      return {
        project: project.name,
        module: module.name,
        uri: module.uri,
        controlName: args.controlName,
        updated,
        changedProperties: result.changedProperties,
        addedProperties: result.addedProperties,
        design: result.design,
      };
    });
  }

  async syncVbe(args: { action?: string; project?: string; component?: string }): Promise<unknown> {
    const action = args.action ?? 'status';
    if (action === 'status') {
      return {
        action,
        connected: false,
        mappings: [],
        conflicts: [],
        message: '离线 MCP 未连接 VBE。',
      };
    }
    if (action !== 'syncNow' && action !== 'pullAll' && action !== 'pushAll') {
      throw new Error(`未知同步动作：${action}。`);
    }
    throw new Error(`离线 MCP 未连接 VBE，不能执行同步动作 ${action}。请在 VS Code 扩展宿主中通过桥接使用 vba_sync_vbe。`);
  }
}

export function createOfflineMcpBackend(root: string): StandaloneMcpBackend {
  return new StandaloneMcpBackend(root);
}

export function createOfflineMcpRouter(root: string, options: { guard?: () => void } = {}): McpRouter {
  return new McpRouter(new StandaloneMcpBackend(root), {
    guard: options.guard,
    serverInfo: { name: MCP_SERVER_NAME, version: MCP_SERVER_VERSION },
  });
}

/* -------------------------------------------------------------------------- */
/* Stdio 入口（两种模式：桥接代理 / 离线工作区）                               */
/* -------------------------------------------------------------------------- */

export interface ParsedServerArgs {
  workspace: string;
  bridgeUrl?: string;
  token?: string;
  help: boolean;
  version: boolean;
}

export function parseServerArgs(argv: readonly string[], env: NodeJS.ProcessEnv = process.env): ParsedServerArgs {
  let workspace: string | undefined;
  let bridgeUrl: string | undefined;
  let token: string | undefined;
  let help = false;
  let version = false;
  for (let index = 0; index < argv.length; index++) {
    const arg = argv[index]!;
    if (arg === '--help' || arg === '-h') { help = true; continue; }
    if (arg === '--version' || arg === '-v') { version = true; continue; }
    let consumed = false;
    for (const [name, assign] of [
      ['--workspace', (value: string) => { workspace = value; }],
      ['--bridge-url', (value: string) => { bridgeUrl = value; }],
      ['--token', (value: string) => { token = value; }],
    ] as const) {
      if (arg === name) {
        const next = argv[++index];
        if (next === undefined) { throw new Error(`缺少参数值：${name}`); }
        assign(next);
        consumed = true;
        break;
      }
      if (arg.startsWith(`${name}=`)) {
        const value = arg.slice(name.length + 1);
        if (!value) { throw new Error(`缺少参数值：${name}`); }
        assign(value);
        consumed = true;
        break;
      }
    }
    if (!consumed) { throw new Error(`未知参数：${arg}`); }
  }
  const rawBridge = bridgeUrl ?? env.VBADMINX_BRIDGE_URL;
  const rawToken = token ?? env.VBADMINX_BRIDGE_TOKEN;
  return {
    workspace: path.resolve(workspace ?? env.VBADMINX_WORKSPACE ?? process.cwd()),
    bridgeUrl: rawBridge?.trim() || undefined,
    token: rawToken?.trim() || undefined,
    help,
    version,
  };
}

export function normalizeBridgeUrl(raw: string): string {
  const trimmed = raw.trim().replace(/\/+$/, '');
  let parsed: URL;
  try { parsed = new URL(trimmed); }
  catch { throw new Error(`无效的桥接地址：${raw}`); }
  if (parsed.protocol !== 'http:' && parsed.protocol !== 'https:') {
    throw new Error(`桥接地址必须为 http 或 https：${raw}`);
  }
  if (!/\/(?:mcp|bridge)$/i.test(parsed.pathname)) {
    parsed.pathname = `${parsed.pathname.replace(/\/+$/, '')}/mcp`;
  }
  return parsed.toString();
}

export type FetchLike = typeof fetch;

function requestIdOf(message: unknown): JsonRpcId | undefined {
  if (!message || typeof message !== 'object' || Array.isArray(message)) { return undefined; }
  if (!Object.prototype.hasOwnProperty.call(message, 'id')) { return undefined; }
  const id = (message as { id?: unknown }).id;
  return typeof id === 'string' || typeof id === 'number' || id === null ? id : undefined;
}

function errorResponseFor(message: unknown, code: number, messageText: string): JsonRpcResponse | null {
  const id = requestIdOf(message);
  if (id === undefined) { return null; }
  return { jsonrpc: '2.0', id, error: { code, message: messageText } };
}

async function forwardBridgeMessage(
  endpoint: string,
  token: string | undefined,
  message: unknown,
  fetchImpl: FetchLike,
): Promise<JsonRpcResponse | JsonRpcResponse[] | null> {
  const headers: Record<string, string> = {
    'Content-Type': 'application/json',
    Accept: 'application/json',
  };
  if (token) { headers.Authorization = `Bearer ${token}`; }
  const response = await fetchImpl(endpoint, {
    method: 'POST',
    headers,
    body: JSON.stringify(message),
  });
  const text = await response.text();
  if (!response.ok) {
    return errorResponseFor(message, JsonRpcErrorCode.ServerError, `Bridge HTTP ${response.status}: ${text.slice(0, 500)}`);
  }
  if (response.status === 202 || response.status === 204 || !text.trim()) { return null; }
  try { return JSON.parse(text) as JsonRpcResponse | JsonRpcResponse[]; }
  catch { return errorResponseFor(message, JsonRpcErrorCode.ParseError, 'Bridge 返回了无效 JSON。'); }
}

export interface StdioServerOptions {
  argv?: readonly string[];
  env?: NodeJS.ProcessEnv;
  stdin?: NodeJS.ReadableStream;
  stdout?: NodeJS.WritableStream;
  stderr?: NodeJS.WritableStream;
  backend?: McpToolBackend;
  fetch?: FetchLike;
}

export async function runStdioServer(options: StdioServerOptions = {}): Promise<void> {
  const argv = options.argv ?? process.argv.slice(2);
  const env = options.env ?? process.env;
  const stdin = options.stdin ?? process.stdin;
  const stdout = options.stdout ?? process.stdout;
  const stderr = options.stderr ?? process.stderr;
  const fetchImpl = options.fetch ?? globalThis.fetch;
  const parsed = parseServerArgs(argv, env);
  if (parsed.help) {
    stderr.write('用法：vbadminx-mcp [--workspace <目录>] [--bridge-url <http://127.0.0.1:端口/mcp> --token <令牌>]\n');
    return;
  }
  if (parsed.version) {
    stdout.write(`${MCP_SERVER_VERSION}\n`);
    return;
  }
  if (typeof fetchImpl !== 'function') { throw new Error('当前 Node.js 运行时不支持 fetch。'); }
  const bridgeUrl = parsed.bridgeUrl ? normalizeBridgeUrl(parsed.bridgeUrl) : undefined;
  const router = bridgeUrl
    ? undefined
    : new McpRouter(options.backend ?? new StandaloneMcpBackend(parsed.workspace), {
      serverInfo: { name: MCP_SERVER_NAME, version: MCP_SERVER_VERSION },
    });

  const writeResponse = (response: unknown): void => { stdout.write(`${JSON.stringify(response)}\n`); };
  let buffer = '';
  let chain: Promise<void> = Promise.resolve();

  const processLine = async (rawLine: string): Promise<void> => {
    const line = rawLine.trim();
    if (!line) { return; }
    let message: unknown;
    try { message = JSON.parse(line); }
    catch {
      writeResponse({ jsonrpc: '2.0', id: null, error: { code: JsonRpcErrorCode.ParseError, message: 'Parse error' } });
      return;
    }
    try {
      const response = bridgeUrl
        ? await forwardBridgeMessage(bridgeUrl, parsed.token, message, fetchImpl)
        : await router!.handle(message);
      if (response === null) { return; }
      if (Array.isArray(response)) { for (const item of response) { writeResponse(item); } }
      else { writeResponse(response); }
    } catch (error) {
      const failure = errorResponseFor(message, JsonRpcErrorCode.ServerError, errorMessage(error));
      if (failure) { writeResponse(failure); }
      stderr.write(`[vbadminx-mcp] ${errorMessage(error)}\n`);
    }
  };

  const enqueue = (line: string): void => { chain = chain.then(() => processLine(line)); };
  (stdin as NodeJS.ReadableStream & { setEncoding?: (encoding: string) => void }).setEncoding?.('utf8');

  await new Promise<void>((resolve, reject) => {
    stdin.on('data', (chunk: Buffer | string) => {
      buffer += typeof chunk === 'string' ? chunk : chunk.toString('utf8');
      let newline = buffer.indexOf('\n');
      while (newline >= 0) {
        const line = buffer.slice(0, newline).replace(/\r$/, '');
        buffer = buffer.slice(newline + 1);
        enqueue(line);
        newline = buffer.indexOf('\n');
      }
    });
    stdin.once('error', reject);
    stdin.once('end', () => {
      if (buffer.trim()) {
        const remaining = buffer.replace(/\r$/, '');
        buffer = '';
        enqueue(remaining);
      }
      chain.then(() => resolve(), reject);
    });
    (stdin as NodeJS.ReadableStream & { resume?: () => void }).resume?.();
  });
}

function runCli(): void {
  runStdioServer().catch(error => {
    process.stderr.write(`[vbadminx-mcp] ${errorMessage(error)}\n`);
    process.exitCode = 1;
  });
}

if (typeof require !== 'undefined' && require.main === module) {
  runCli();
}
