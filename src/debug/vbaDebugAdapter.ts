import { readdir, readFile } from 'node:fs/promises';
import * as http from 'node:http';
import type { AddressInfo } from 'node:net';
import path from 'node:path';
import { randomBytes, randomUUID, timingSafeEqual } from 'node:crypto';
import * as vscode from 'vscode';
import {
  VbaRuntime,
  buildVbeDebugHelperModule,
  findProcedureAtLine,
  instrumentModuleForVbeDebug,
  type VbaExecutionStop,
  type VbaModuleSource,
} from './vbaRuntime';
import {
  parseVbeUri,
  splitVbeHeadersAndBody,
  type VbeBridgeTransport,
  type VbeComponentInfo,
  type VbeMacroResult,
  type VbeProjectInfo,
} from '../vbe/types';

const DEBUG_TYPE = 'vba';
const THREAD_ID = 1;
const HELPER_MODULE = 'VBAdminxDebug';
const MAX_EVENT_BODY_BYTES = 2 * 1024 * 1024;
const VBE_EVAL_TIMEOUT_MS = 3000;
const VBE_SHUTDOWN_WAIT_MS = 1500;

interface DapRequest {
  seq: number;
  type?: string;
  command: string;
  arguments?: Record<string, unknown>;
}

interface DapSource {
  name?: string;
  path?: string;
  sourceReference?: number;
}

interface StoredBreakpointSource {
  source: string;
  lines: number[];
}

interface VbeLocalInfo {
  name: string;
  value: string;
  type?: string;
}

interface VbePausedInfo {
  module: string;
  line: number;
  procedure?: string;
  locals: VbeLocalInfo[];
  stack: string[];
}

interface VbeFrame {
  id: number;
  name: string;
  source?: { name: string; path?: string };
  line: number;
  column: number;
}

interface VbePendingEval {
  resolve: (result: { ok: boolean; text: string }) => void;
  timer: ReturnType<typeof setTimeout>;
}

export interface VbaDebugDependencies {
  getTransport?: () => VbeBridgeTransport | undefined;
  transport?: VbeBridgeTransport;
  /** 显式别名，便于与 api.ts 的 VbeBridgeTransport 注入风格对齐。 */
  vbe?: VbeBridgeTransport;
  vbeTransport?: VbeBridgeTransport;
  getVbeTransport?: () => VbeBridgeTransport | undefined;
}

export type VbaDebugDepsSource = VbaDebugDependencies | VbeBridgeTransport;

function errorMessage(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}

function delay(ms: number): Promise<void> {
  return new Promise(resolve => {
    const timer = setTimeout(resolve, ms);
    // 不让断开等待阻塞进程退出（测试/扩展宿主关闭时）。
    if (typeof timer === 'object' && typeof (timer as { unref?: () => void }).unref === 'function') {
      (timer as { unref: () => void }).unref();
    }
  });
}

function makeTransportGetter(deps?: VbaDebugDepsSource): () => VbeBridgeTransport | undefined {
  if (!deps) { return () => undefined; }
  const anyDeps = deps as VbaDebugDependencies & Partial<VbeBridgeTransport>;
  if (typeof anyDeps.getTransport === 'function') { return () => anyDeps.getTransport?.(); }
  if (typeof anyDeps.getVbeTransport === 'function') { return () => anyDeps.getVbeTransport?.(); }
  if (anyDeps.transport) { return () => anyDeps.transport; }
  if (anyDeps.vbeTransport) { return () => anyDeps.vbeTransport; }
  if (anyDeps.vbe) { return () => anyDeps.vbe; }
  if (typeof anyDeps.runMacro === 'function' && typeof anyDeps.evalImmediate === 'function') {
    return () => anyDeps as VbeBridgeTransport;
  }
  return () => undefined;
}

function normalizeKey(value: string): string {
  return value.trim().replace(/\\/g, '/').replace(/\/+$/, '').toLowerCase();
}

function sourceBasename(source: string): string {
  let value = source;
  if (/^vbe:\/\//i.test(value)) {
    try {
      const parsed = parseVbeUri(value);
      if (parsed) { value = `${parsed.component}${parsed.extension}`; }
    } catch { /* keep original */ }
  }
  const normalized = value.replace(/\\/g, '/').replace(/\/+$/, '');
  const index = normalized.lastIndexOf('/');
  return index >= 0 ? normalized.slice(index + 1) : normalized;
}

function stripSourceExtension(value: string): string {
  return value.replace(/\.(?:bas|cls|frm)$/i, '');
}

function extractVbeModuleName(code: string): string | undefined {
  const match = /^\s*Attribute\s+VB_Name\s*=\s*"([^"]+)"/mi.exec(code);
  return match?.[1];
}

function moduleNameFromPath(file: string): string {
  return stripSourceExtension(path.basename(file.replace(/\\/g, '/')) || 'Module1') || 'Module1';
}

function isExplicitUriString(value: string): boolean {
  return /^[a-zA-Z][a-zA-Z0-9+.-]*:/.test(value) && !/^[a-zA-Z]:[\\/]/.test(value);
}

function parseSourceUri(value: string): vscode.Uri {
  return isExplicitUriString(value) ? vscode.Uri.parse(value) : vscode.Uri.file(value);
}

export class VbaDebugSession implements vscode.DebugAdapter {
  private readonly emitter = new vscode.EventEmitter<vscode.DebugProtocolMessage>();
  readonly onDidSendMessage: vscode.Event<vscode.DebugProtocolMessage> = this.emitter.event;

  private readonly transportGetter: () => VbeBridgeTransport | undefined;
  private seq = 1;
  private disposed = false;
  private launched = false;
  private started = false;
  private stopping = false;

  private launchConfig: vscode.DebugConfiguration = {
    type: DEBUG_TYPE,
    name: 'Debug VBA Macro',
    request: 'launch',
  };

  private readonly breakpointsBySource = new Map<string, StoredBreakpointSource>();

  // 离线 VbaRuntime 路由
  private runtime?: VbaRuntime;
  private runtimeOutputSub?: { dispose(): void };
  private offlinePumpActive = false;
  private lastOfflineStop?: VbaExecutionStop;

  // VBE 路由
  private transport?: VbeBridgeTransport;
  private vbeProject?: string;
  private vbeComponent?: string;
  private vbeProcedure?: string;
  private vbeComponents: VbeComponentInfo[] = [];
  private vbeActive = false;
  private vbeStoppedByUser = false;
  private vbePaused?: VbePausedInfo;
  private vbeFramesCache?: VbeFrame[];
  private vbeExpectedStopReason: 'breakpoint' | 'step' | 'entry' = 'breakpoint';
  private vbeHelperTerminated = false;
  private readonly vbeTerminatedWaiters: Array<() => void> = [];
  private readonly vbeAuthToken = randomBytes(24).toString('hex');
  private readonly vbeHeaderOffsetsBySource = new Map<string, number>();
  private readonly vbeHeaderOffsetsByComponent = new Map<string, number>();
  private vbeServer?: http.Server;
  private vbeEndpointUrl?: string;
  private readonly vbeCommandQueue: string[] = [];
  private readonly vbePendingEvals = new Map<string, VbePendingEval>();
  private readonly vbeOriginalComponents = new Map<string, string>();
  private vbeHelperName = HELPER_MODULE;
  private vbeHelperExisted = false;
  private vbeHelperInjected = false;
  private vbeHelperOriginalCode?: string;
  private vbeCleanupPromise?: Promise<void>;
  private vbeRunDone?: Promise<void>;
  private vbeLocalsRefs = new Map<number, number>();
  private vbeRefFrames = new Map<number, number>();
  private vbeNextRef = 1_000_000;
  private terminatedSent = false;

  constructor(deps?: VbaDebugDepsSource) {
    this.transportGetter = makeTransportGetter(deps);
  }

  // -------------------------------------------------------------------------
  // DAP transport
  // -------------------------------------------------------------------------

  handleMessage(message: vscode.DebugProtocolMessage): void {
    const request = message as unknown as DapRequest;
    if (!request || typeof request.command !== 'string') { return; }
    if (request.type !== undefined && request.type !== 'request') { return; }
    void this.dispatch(request).catch(error => {
      this.sendErrorResponse(request, errorMessage(error));
    });
  }

  private fireMessage(message: Record<string, unknown>): void {
    if (this.disposed) { return; }
    this.emitter.fire({ seq: this.seq, ...message } as unknown as vscode.DebugProtocolMessage);
    this.seq += 1;
  }

  private sendEvent(event: string, body?: unknown): void {
    const message: Record<string, unknown> = { type: 'event', event };
    if (body !== undefined) { message.body = body; }
    this.fireMessage(message);
  }

  private sendResponse(request: DapRequest, body?: unknown): void {
    const message: Record<string, unknown> = {
      type: 'response',
      request_seq: request.seq,
      success: true,
      command: request.command,
    };
    if (body !== undefined) { message.body = body; }
    this.fireMessage(message);
  }

  private sendErrorResponse(request: DapRequest, message: string): void {
    this.fireMessage({
      type: 'response',
      request_seq: request.seq,
      success: false,
      command: request.command,
      message,
      body: { error: { id: 1, format: message, showUser: true } },
    });
  }

  private sendOutput(text: string, category: 'stdout' | 'stderr' = 'stdout'): void {
    if (!text) { return; }
    this.sendEvent('output', { category, output: text });
  }

  private sendTerminated(): void {
    if (this.terminatedSent) { return; }
    this.terminatedSent = true;
    this.sendEvent('terminated', {});
  }

  // -------------------------------------------------------------------------
  // 请求分发
  // -------------------------------------------------------------------------

  private async dispatch(request: DapRequest): Promise<void> {
    const args = (request.arguments ?? {}) as Record<string, unknown>;
    switch (request.command) {
      case 'initialize': {
        this.sendResponse(request, {
          supportsConfigurationDoneRequest: true,
          supportsEvaluateForHovers: true,
          supportsSetVariable: true,
          supportsTerminateRequest: true,
          supportsConditionalBreakpoints: false,
          supportsHitConditionalBreakpoints: false,
          supportsLogPoints: false,
          supportsExceptionInfoRequest: false,
          supportsRestartRequest: false,
          exceptionBreakpointFilters: [],
        });
        return;
      }
      case 'launch':
      case 'attach': {
        await this.handleLaunch(request, request.command === 'attach');
        return;
      }
      case 'setBreakpoints': {
        await this.handleSetBreakpoints(request, args);
        return;
      }
      case 'setExceptionBreakpoints':
      case 'setFunctionBreakpoints': {
        this.sendResponse(request, { breakpoints: [] });
        return;
      }
      case 'configurationDone': {
        this.sendResponse(request, {});
        void this.startExecution();
        return;
      }
      case 'threads': {
        this.sendResponse(request, { threads: [{ id: THREAD_ID, name: 'VBA Main Thread' }] });
        return;
      }
      case 'stackTrace': {
        this.handleStackTrace(request, args);
        return;
      }
      case 'scopes': {
        this.handleScopes(request, args);
        return;
      }
      case 'variables': {
        this.handleVariables(request, args);
        return;
      }
      case 'setVariable': {
        await this.handleSetVariable(request, args);
        return;
      }
      case 'continue':
      case 'next':
      case 'stepIn':
      case 'stepOut': {
        this.handleResumeRequest(request, request.command);
        return;
      }
      case 'pause': {
        this.handlePause(request);
        return;
      }
      case 'evaluate': {
        await this.handleEvaluate(request, args);
        return;
      }
      case 'disconnect':
      case 'terminate': {
        await this.stopAndCleanup();
        this.sendResponse(request, {});
        return;
      }
      default: {
        // 未知/可选请求返回空成功，避免 VS Code 因未实现的可选请求报错。
        this.sendResponse(request, {});
        return;
      }
    }
  }

  private async handleLaunch(request: DapRequest, attach: boolean): Promise<void> {
    const args = (request.arguments ?? {}) as Record<string, unknown>;
    const base: vscode.DebugConfiguration = {
      type: typeof args.type === 'string' ? args.type : DEBUG_TYPE,
      name: typeof args.name === 'string' ? args.name : attach ? 'Attach VBE' : 'Debug VBA Macro',
      request: attach ? 'attach' : 'launch',
      ...args,
    };
    if (!base.type) { base.type = DEBUG_TYPE; }
    if (!base.name) { base.name = attach ? 'Attach VBE' : 'Debug VBA Macro'; }
    if (!base.request) { base.request = attach ? 'attach' : 'launch'; }
    this.launchConfig = base;
    this.applyLaunchBreakpoints(args);
    this.launched = true;
    this.sendResponse(request, {});
    this.sendEvent('initialized', {});
  }

  private applyLaunchBreakpoints(args: Record<string, unknown>): void {
    if (!Array.isArray(args.breakpoints)) { return; }
    const grouped = new Map<string, StoredBreakpointSource>();
    for (const raw of args.breakpoints as unknown[]) {
      if (!raw || typeof raw !== 'object') { continue; }
      const item = raw as Record<string, unknown>;
      const component = typeof item.component === 'string' ? item.component.trim() : '';
      const line = Number(item.line);
      if (!component || !Number.isFinite(line) || line < 1) { continue; }
      const key = normalizeKey(component);
      const entry = grouped.get(key) ?? { source: component, lines: [] };
      entry.lines.push(Math.floor(line));
      grouped.set(key, entry);
    }
    for (const [key, entry] of grouped) {
      const lines = [...new Set(entry.lines)].sort((a, b) => a - b);
      this.breakpointsBySource.set(key, { source: entry.source, lines });
    }
  }

  private async handleSetBreakpoints(request: DapRequest, args: Record<string, unknown>): Promise<void> {
    const source = (args.source ?? {}) as DapSource;
    const key = source.path ?? source.name ?? (typeof this.launchConfig.file === 'string' ? this.launchConfig.file : 'unknown');
    const lines: number[] = [];
    if (Array.isArray(args.breakpoints)) {
      for (const item of args.breakpoints as Array<Record<string, unknown>>) {
        const line = Number(item?.line);
        if (Number.isFinite(line) && line >= 1) { lines.push(Math.floor(line)); }
      }
    } else if (Array.isArray(args.lines)) {
      for (const item of args.lines as unknown[]) {
        const line = Number(item);
        if (Number.isFinite(line) && line >= 1) { lines.push(Math.floor(line)); }
      }
    }
    const uniqueLines = [...new Set(lines)].sort((a, b) => a - b);
    if (uniqueLines.length === 0) {
      this.breakpointsBySource.delete(normalizeKey(key));
    } else {
      this.breakpointsBySource.set(normalizeKey(key), { source: key, lines: uniqueLines });
    }

    const verifiedByLine = new Map<number, boolean>();
    if (this.runtime) {
      const results = this.runtime.setBreakpoints(key, uniqueLines);
      for (const result of results) { verifiedByLine.set(result.line, result.verified); }
    }
    if (this.vbeActive) {
      const component = this.componentNameForSource(key, this.vbeComponents);
      await this.ensureVbeHeaderOffset(key, component);
      this.vbeCommandQueue.push(`breakpoints|${this.vbeBreakpointsCsv()}`);
    } else if (uniqueLines.length > 0 && this.transportGetter()) {
      await this.ensureVbeHeaderOffset(key, this.componentNameForSource(key, this.vbeComponents));
    }
    this.sendResponse(request, {
      breakpoints: uniqueLines.map(line => ({
        verified: verifiedByLine.get(line) ?? true,
        line,
      })),
    });
  }

  // -------------------------------------------------------------------------
  // 启动与双路由
  // -------------------------------------------------------------------------

  private detectActiveProcedure(): string | undefined {
    const editor = vscode.window.activeTextEditor;
    if (!editor) { return undefined; }
    try {
      return findProcedureAtLine(editor.document.getText(), editor.selection.active.line + 1);
    } catch {
      return undefined;
    }
  }

  private applyConfigDefaults(): void {
    const config = this.launchConfig;
    if (!config.procedure && typeof config.entry === 'string') { config.procedure = config.entry; }
    if (!config.procedure && typeof config.macro === 'string') { config.procedure = config.macro; }
    if (!config.procedure) {
      const detected = this.detectActiveProcedure();
      if (detected) { config.procedure = detected; }
    }
    if (!config.procedure) { config.procedure = 'Main'; }

    const editor = vscode.window.activeTextEditor;
    const document = editor?.document;
    if (!config.file && !config.program && document && document.uri.scheme !== 'vbe'
      && (document.languageId === 'vba' || /\.(bas|cls|frm)$/i.test(document.fileName))) {
      config.file = document.uri.fsPath;
    }
    if (typeof config.stopOnEntry !== 'boolean') { config.stopOnEntry = false; }
    if (typeof config.noDebug !== 'boolean') { config.noDebug = false; }
  }

  private async startExecution(): Promise<void> {
    if (this.started) { return; }
    this.started = true;
    try {
      this.applyConfigDefaults();
      const transport = this.transportGetter();
      let connected = false;
      if (transport) {
        try {
          const projects = await transport.listProjects();
          connected = Array.isArray(projects) && projects.length > 0;
        } catch {
          connected = false;
        }
      }
      if (connected && transport) {
        this.transport = transport;
        const target = await this.resolveVbeTarget(transport, this.launchConfig);
        if (!target) {
          this.sendOutput('VBAdminx: 无法解析 VBE 目标（project/component/procedure）。请检查调试配置。\n', 'stderr');
          this.sendTerminated();
          return;
        }
        this.vbeProject = target.project;
        this.vbeComponent = target.component;
        this.vbeProcedure = target.procedure;
        if (this.launchConfig.noDebug === true) {
          await this.runVbeNoDebug(transport, target.project, target.component, target.procedure);
        } else if (this.launchConfig.request === 'attach' || this.launchConfig.useVbeInstrumentation !== false) {
          await this.startVbeInstrumentedDebug(transport, target.project, target.component, target.procedure);
        } else {
          await this.runVbeNoDebug(transport, target.project, target.component, target.procedure);
        }
      } else if (this.launchConfig.request === 'attach') {
        this.sendOutput('VBAdminx: 无法附着到 VBE（尚未连接或未检测到可用的 VBA 工程）。\n', 'stderr');
        this.sendTerminated();
        return;
      } else {
        await this.startOffline();
      }
    } catch (error) {
      this.sendOutput(`VBAdminx debug error: ${errorMessage(error)}\n`, 'stderr');
      await this.cleanupAfterFailure();
      this.sendTerminated();
    }
  }

  private async cleanupAfterFailure(): Promise<void> {
    if (this.runtime) {
      this.runtime.cancel();
      this.runtimeOutputSub?.dispose();
      this.runtimeOutputSub = undefined;
      this.runtime = undefined;
    }
    await this.cleanupVbeResources();
    await this.closeVbeServer();
  }

  // -------------------------------------------------------------------------
  // 离线 VbaRuntime 路由
  // -------------------------------------------------------------------------

  private async readTextUri(uri: vscode.Uri): Promise<string> {
    try {
      const document = await vscode.workspace.openTextDocument(uri);
      return document.getText();
    } catch {
      const bytes = await vscode.workspace.fs.readFile(uri);
      return new TextDecoder('utf-8', { fatal: false }).decode(bytes);
    }
  }

  private async loadOfflineSources(config: vscode.DebugConfiguration): Promise<VbaModuleSource[]> {
    const sources: VbaModuleSource[] = [];
    if (Array.isArray(config.modules)) {
      let index = 0;
      for (const rawEntry of config.modules as unknown[]) {
        index += 1;
        if (typeof rawEntry === 'string') {
          const uri = parseSourceUri(rawEntry);
          const code = await this.readTextUri(uri);
          sources.push({
            name: extractVbeModuleName(code) ?? moduleNameFromPath(uri.fsPath || uri.path || `Module${index}`),
            code,
            file: uri.scheme === 'file' ? uri.fsPath : rawEntry,
          });
          continue;
        }
        if (!rawEntry || typeof rawEntry !== 'object') { continue; }
        const entry = rawEntry as Record<string, unknown>;
        let file = typeof entry.file === 'string' ? entry.file : typeof entry.path === 'string' ? entry.path : undefined;
        let code = typeof entry.code === 'string' ? entry.code : undefined;
        if (code === undefined && file) {
          const uri = parseSourceUri(file);
          code = await this.readTextUri(uri);
        }
        if (code === undefined) { continue; }
        const name = typeof entry.name === 'string' && entry.name.trim()
          ? entry.name.trim()
          : (extractVbeModuleName(code) ?? moduleNameFromPath(file ?? `Module${index}`));
        sources.push({
          name,
          code,
          file,
          kind: typeof entry.kind === 'string' ? entry.kind : undefined,
        });
      }
    }
    if (sources.length > 0) { return sources; }

    const activeDocument = vscode.window.activeTextEditor?.document;
    const configured = typeof config.file === 'string' ? config.file
      : typeof config.program === 'string' ? config.program
        : undefined;
    let code: string | undefined;
    let filePath: string | undefined;
    let kind: string | undefined;

    if (configured) {
      const uri = parseSourceUri(configured);
      code = await this.readTextUri(uri);
      filePath = uri.scheme === 'file' ? uri.fsPath : uri.toString();
      kind = uri.fsPath.toLowerCase().endsWith('.cls') ? 'class' : uri.fsPath.toLowerCase().endsWith('.frm') ? 'form' : undefined;
    } else if (activeDocument && (activeDocument.languageId === 'vba'
      || /\.(bas|cls|frm)$/i.test(activeDocument.fileName)
      || activeDocument.uri.scheme === 'vbe')) {
      code = activeDocument.getText();
      filePath = activeDocument.uri.scheme === 'file' ? activeDocument.uri.fsPath : activeDocument.uri.toString();
      if (activeDocument.uri.scheme === 'vbe') {
        const parsed = parseVbeUri(activeDocument.uri.toString());
        if (parsed?.extension === '.cls') { kind = 'class'; }
        if (parsed?.extension === '.frm') { kind = 'form'; }
      } else if (/\.cls$/i.test(activeDocument.fileName)) { kind = 'class'; }
      else if (/\.frm$/i.test(activeDocument.fileName)) { kind = 'form'; }
    }
    if (code === undefined) {
      throw new Error('未找到 VBA 源文件。请在配置中提供 file/program/modules，或打开 .bas/.cls/.frm/vbe: 文件。');
    }
    const moduleName = typeof config.moduleName === 'string' && config.moduleName.trim()
      ? config.moduleName.trim()
      : (extractVbeModuleName(code) ?? moduleNameFromPath(configured ?? (filePath ?? 'Module1')));
    const loaded: VbaModuleSource[] = [{
      name: moduleName,
      code,
      file: filePath,
      kind: typeof config.moduleKind === 'string' ? config.moduleKind : kind,
    }];

    // 同工作区协同加载其他 .bas/.cls/.frm 模块，支持离线跨模块过程调用与立即窗口求值。
    try {
      const targetUri = filePath ? parseSourceUri(filePath) : activeDocument?.uri;
      const folder = (targetUri && typeof vscode.workspace.getWorkspaceFolder === 'function'
        ? vscode.workspace.getWorkspaceFolder(targetUri)
        : undefined)
        ?? vscode.workspace.workspaceFolders?.[0];
      const rootFsPath = folder?.uri.scheme === 'file'
        ? folder.uri.fsPath
        : (filePath && !isExplicitUriString(filePath) ? path.dirname(filePath) : undefined);
      const seenFiles = new Set(loaded.map(item => (item.file ?? '').toLowerCase()));
      const siblingPaths: string[] = [];

      if (rootFsPath) {
        const queue: string[] = [rootFsPath];
        while (queue.length > 0 && siblingPaths.length < 100) {
          const dir = queue.shift()!;
          let entries: Array<{ name: string; isDirectory(): boolean; isFile(): boolean }> = [];
          try {
            entries = await readdir(dir, { withFileTypes: true });
          } catch {
            continue;
          }
          for (const entry of entries) {
            if (siblingPaths.length >= 100) { break; }
            const fullPath = path.join(dir, entry.name);
            if (entry.isDirectory()) {
              if (!/^(?:node_modules|\.git|\.svn|\.vscode-test|dist|output)$/i.test(entry.name)) {
                queue.push(fullPath);
              }
            } else if (entry.isFile() && /\.(?:bas|cls|frm)$/i.test(entry.name)) {
              siblingPaths.push(fullPath);
            }
          }
        }
      } else if (folder && typeof vscode.workspace.findFiles === 'function') {
        const siblings = await vscode.workspace.findFiles(
          new vscode.RelativePattern(folder, '**/*.{bas,cls,frm}'),
          '**/node_modules/**',
          100,
        );
        for (const sibling of siblings) { siblingPaths.push(sibling.fsPath); }
      }

      const utf8Strict = new TextDecoder('utf-8', { fatal: true });
      for (const siblingPath of siblingPaths) {
        if (seenFiles.has(siblingPath.toLowerCase())) { continue; }
        try {
          const siblingCode = rootFsPath
            ? utf8Strict.decode(await readFile(siblingPath))
            : await this.readTextUri(vscode.Uri.file(siblingPath));
          const siblingKind = siblingPath.toLowerCase().endsWith('.cls')
            ? 'class'
            : siblingPath.toLowerCase().endsWith('.frm') ? 'form' : undefined;
          loaded.push({
            name: extractVbeModuleName(siblingCode) ?? moduleNameFromPath(siblingPath),
            code: siblingCode,
            file: siblingPath,
            kind: siblingKind,
          });
          seenFiles.add(siblingPath.toLowerCase());
        } catch {
          // 忽略编码或读取异常的兄弟文件，不阻断当前模块调试。
        }
      }
    } catch {
      // 测试桩环境无文件系统或 findFiles 时保持单模块加载。
    }

    return loaded;
  }

  private async startOffline(): Promise<void> {
    const sources = await this.loadOfflineSources(this.launchConfig);
    const runtime = new VbaRuntime();
    this.runtime = runtime;
    this.runtimeOutputSub = runtime.onEvent(event => {
      if (event.type === 'output') { this.sendOutput(event.text, event.category); }
    });
    for (let i = 0; i < sources.length; i += 1) {
      const source = sources[i]!;
      try {
        runtime.addModule(source.name, source.code, { file: source.file, kind: source.kind });
      } catch (error) {
        if (i === 0) { throw error; }
      }
    }
    const noDebug = this.launchConfig.noDebug === true;
    if (!noDebug) {
      for (const entry of this.breakpointsBySource.values()) {
        runtime.setBreakpoints(entry.source, entry.lines);
      }
    }
    const procedure = String(this.launchConfig.procedure ?? 'Main');
    try {
      runtime.beginStart(procedure, this.launchConfig.stopOnEntry === true && !noDebug);
    } catch (error) {
      this.sendOutput(`VBAdminx error: ${errorMessage(error)}\n`, 'stderr');
      this.sendTerminated();
      return;
    }
    this.startOfflinePump(runtime);
  }

  private handleOfflineStop(stop: VbaExecutionStop): void {
    this.lastOfflineStop = stop;
    if (stop.reason === 'completed' || stop.reason === 'terminated') {
      this.sendTerminated();
      return;
    }
    if (stop.reason === 'running') { return; }
    if (stop.reason === 'exception') {
      this.sendEvent('stopped', {
        reason: 'exception',
        description: stop.description ?? stop.text ?? 'VBA runtime error',
        text: stop.text ?? stop.description ?? 'VBA runtime error',
        threadId: THREAD_ID,
        allThreadsStopped: true,
      });
      return;
    }
    this.sendEvent('stopped', {
      reason: stop.reason,
      description: stop.description ?? `Paused at line ${stop.line ?? '?'}`,
      text: stop.description,
      threadId: THREAD_ID,
      allThreadsStopped: true,
    });
  }

  private resumeOffline(kind: 'continue' | 'stepOver' | 'stepInto' | 'stepOut'): void {
    const runtime = this.runtime;
    if (!runtime || this.offlinePumpActive) { return; }
    if (runtime.getState() !== 'paused') {
      if (runtime.getState() === 'completed') { this.sendTerminated(); }
      return;
    }
    runtime.beginResume(kind);
    this.startOfflinePump(runtime);
  }

  private startOfflinePump(runtime: VbaRuntime): void {
    this.offlinePumpActive = true;
    const pump = async (): Promise<void> => {
      try {
        while (this.runtime === runtime) {
          const result = runtime.pump(200);
          if (result.reason === 'running') {
            await new Promise<void>(resolve => setImmediate(resolve));
            continue;
          }
          this.offlinePumpActive = false;
          this.handleOfflineStop(result);
          return;
        }
        this.offlinePumpActive = false;
      } catch (error) {
        this.offlinePumpActive = false;
        this.sendOutput(`VBAdminx error: ${errorMessage(error)}\n`, 'stderr');
        this.sendTerminated();
      }
    };
    void pump();
  }

  private handleOfflineEvaluate(request: DapRequest, expression: string, args: Record<string, unknown>): void {
    const runtime = this.runtime;
    if (!runtime) { throw new Error('No active VBA debug session'); }
    const frameId = typeof args.frameId === 'number' ? args.frameId : undefined;
    const context = typeof args.context === 'string' ? args.context : 'repl';
    if (context === 'repl') {
      const result = runtime.evaluateImmediate(expression, frameId);
      const display = result.emittedOutput && result.result ? '' : result.result;
      this.sendResponse(request, {
        result: display,
        type: result.type,
        variablesReference: result.variablesReference,
      });
      return;
    }
    const result = runtime.evaluateExpression(expression, frameId);
    this.sendResponse(request, {
      result: result.result,
      type: result.type,
      variablesReference: result.variablesReference,
    });
  }

  // -------------------------------------------------------------------------
  // 栈 / 作用域 / 变量
  // -------------------------------------------------------------------------

  private handleStackTrace(request: DapRequest, args: Record<string, unknown>): void {
    if (this.vbePaused && this.vbeActive) {
      const frames = this.getVbeFrames();
      const start = typeof args.startFrame === 'number' ? Math.max(0, Math.floor(args.startFrame)) : 0;
      const levels = typeof args.levels === 'number' && args.levels > 0 ? Math.floor(args.levels) : frames.length;
      this.sendResponse(request, {
        stackFrames: frames.slice(start, start + levels).map(frame => ({
          id: frame.id,
          name: frame.name,
          source: frame.source,
          line: frame.line,
          column: frame.column,
        })),
        totalFrames: frames.length,
      });
      return;
    }
    if (this.runtime) {
      const frames = this.runtime.getStackTrace();
      const start = typeof args.startFrame === 'number' ? Math.max(0, Math.floor(args.startFrame)) : 0;
      const levels = typeof args.levels === 'number' && args.levels > 0 ? Math.floor(args.levels) : frames.length;
      this.sendResponse(request, {
        stackFrames: frames.slice(start, start + levels).map(frame => {
          const file = frame.file;
          const isPath = /^[a-zA-Z]:[\\/]|^\/|^\\\\/.test(file);
          return {
            id: frame.id,
            name: frame.name,
            source: isPath ? { name: path.basename(file.replace(/\\/g, '/')), path: file } : { name: frame.moduleName },
            line: Math.max(1, frame.line),
            column: Math.max(1, frame.column),
          };
        }),
        totalFrames: frames.length,
      });
      return;
    }
    this.sendResponse(request, { stackFrames: [], totalFrames: 0 });
  }

  private handleScopes(request: DapRequest, args: Record<string, unknown>): void {
    const frameId = typeof args.frameId === 'number' ? args.frameId : 0;
    if (this.vbePaused && this.vbeActive) {
      const frames = this.getVbeFrames();
      if (!frames.some(frame => frame.id === frameId)) {
        this.sendResponse(request, { scopes: [] });
        return;
      }
      const variablesReference = this.getVbeLocalsScopeRef(frameId);
      this.sendResponse(request, {
        scopes: [{
          name: 'Locals',
          variablesReference,
          expensive: false,
          presentationHint: 'locals',
        }],
      });
      return;
    }
    if (this.runtime) {
      const scopes = this.runtime.getScopes(frameId).map(scope => ({
        name: scope.name,
        variablesReference: scope.variablesReference,
        expensive: scope.expensive,
        ...(scope.presentationHint ? { presentationHint: scope.presentationHint } : {}),
      }));
      this.sendResponse(request, { scopes });
      return;
    }
    this.sendResponse(request, { scopes: [] });
  }

  private getVbeLocalsScopeRef(frameId: number): number {
    const existing = this.vbeLocalsRefs.get(frameId);
    if (existing !== undefined) { return existing; }
    const ref = this.vbeNextRef;
    this.vbeNextRef += 1;
    this.vbeLocalsRefs.set(frameId, ref);
    this.vbeRefFrames.set(ref, frameId);
    return ref;
  }

  private handleVariables(request: DapRequest, args: Record<string, unknown>): void {
    const ref = typeof args.variablesReference === 'number' ? args.variablesReference : 0;
    if (this.vbeRefFrames.has(ref) && this.vbePaused) {
      const locals = this.vbePaused.locals.map(local => ({
        name: local.name,
        value: local.value,
        type: local.type ?? 'Variant',
        variablesReference: 0,
      }));
      this.sendResponse(request, { variables: locals });
      return;
    }
    if (this.runtime) {
      const variables = this.runtime.getVariables(ref).map(variable => ({
        name: variable.name,
        value: variable.value,
        type: variable.type,
        variablesReference: variable.variablesReference,
        ...(variable.evaluateName ? { evaluateName: variable.evaluateName } : {}),
      }));
      this.sendResponse(request, { variables });
      return;
    }
    this.sendResponse(request, { variables: [] });
  }

  private async handleSetVariable(request: DapRequest, args: Record<string, unknown>): Promise<void> {
    const ref = typeof args.variablesReference === 'number' ? args.variablesReference : 0;
    const name = typeof args.name === 'string' ? args.name : '';
    const value = typeof args.value === 'string' ? args.value : '';
    if (this.runtime) {
      const variable = this.runtime.setVariable(ref, name, value);
      this.sendResponse(request, {
        value: variable.value,
        type: variable.type,
        variablesReference: variable.variablesReference,
      });
      return;
    }
    if (this.vbePaused && this.vbeRefFrames.has(ref)) {
      const result = await this.requestVbeHelperEval(`${name} = ${value}`);
      if (!result.ok || result.text.startsWith('Error: ')) {
        throw new Error(result.text || `Cannot set VBE variable: ${name}`);
      }
      const local = this.vbePaused.locals.find(item => item.name.toLowerCase() === name.toLowerCase());
      if (local) { local.value = value; }
      this.sendResponse(request, { value, type: local?.type ?? 'Variant', variablesReference: 0 });
      return;
    }
    throw new Error('No active variable scope');
  }

  private getVbeFrames(): VbeFrame[] {
    if (this.vbeFramesCache) { return this.vbeFramesCache; }
    const paused = this.vbePaused;
    if (!paused) { return []; }
    const frames: VbeFrame[] = [];
    const source = this.vbeSourceForComponent(paused.module);
    const proc = (paused.procedure ?? '').trim();
    const topName = proc
      ? (proc.includes('.') ? proc : `${paused.module}.${proc}`)
      : (paused.module || 'VBA');
    frames.push({ id: 1, name: topName, source, line: Math.max(1, paused.line), column: 1 });
    const stack = [...paused.stack].reverse();
    for (const entry of stack) {
      if (frames.length === 1 && entry.toLowerCase() === topName.toLowerCase()) { continue; }
      frames.push({ id: frames.length + 1, name: entry, line: 1, column: 1 });
    }
    this.vbeFramesCache = frames;
    return frames;
  }

  private vbeSourceForComponent(componentName: string): { name: string; path?: string } {
    const target = componentName.trim().toLowerCase();
    for (const entry of this.breakpointsBySource.values()) {
      const resolved = this.componentNameForSource(entry.source, this.vbeComponents);
      if (resolved && resolved.toLowerCase() === target) {
        const base = sourceBasename(entry.source);
        if (/^[a-zA-Z]:[\\/]|^\/|^\\\\/.test(entry.source) || /^vbe:\/\//i.test(entry.source)) {
          return { name: base, path: entry.source };
        }
        return { name: base };
      }
    }
    const editor = vscode.window.activeTextEditor;
    if (editor?.document) {
      const doc = editor.document;
      const base = stripSourceExtension(path.basename(doc.fileName || doc.uri.path)).toLowerCase();
      if (base === target) {
        if (doc.uri.scheme === 'file') {
          return { name: path.basename(doc.uri.fsPath), path: doc.uri.fsPath };
        }
        return { name: `${componentName}`, path: doc.uri.toString() };
      }
    }
    return { name: componentName || 'VBA' };
  }

  // -------------------------------------------------------------------------
  // 继续 / 单步 / 暂停
  // -------------------------------------------------------------------------

  private handleResumeRequest(request: DapRequest, command: 'continue' | 'next' | 'stepIn' | 'stepOut'): void {
    if (this.vbePaused && this.vbeActive) {
      const helperCommand = command === 'continue' ? 'continue'
        : command === 'next' ? 'next'
          : command === 'stepIn' ? 'stepin' : 'stepout';
      this.vbeExpectedStopReason = command === 'continue' ? 'breakpoint' : 'step';
      this.vbeCommandQueue.push(helperCommand);
      this.vbePaused = undefined;
      this.vbeFramesCache = undefined;
      this.vbeLocalsRefs.clear();
      this.vbeRefFrames.clear();
      if (command === 'continue') {
        this.sendResponse(request, { allThreadsContinued: true });
      } else {
        this.sendResponse(request, {});
      }
      this.sendEvent('continued', { threadId: THREAD_ID, allThreadsContinued: true });
      return;
    }
    if (this.runtime) {
      if (command === 'continue') {
        this.sendResponse(request, { allThreadsContinued: true });
      } else {
        this.sendResponse(request, {});
      }
      this.sendEvent('continued', { threadId: THREAD_ID, allThreadsContinued: true });
      const kind = command === 'continue' ? 'continue'
        : command === 'next' ? 'stepOver'
          : command === 'stepIn' ? 'stepInto' : 'stepOut';
      this.resumeOffline(kind);
      return;
    }
    if (command === 'continue') {
      this.sendResponse(request, { allThreadsContinued: true });
    } else {
      this.sendResponse(request, {});
    }
  }

  private handlePause(request: DapRequest): void {
    if (this.runtime) {
      this.runtime.requestPause();
    } else if (this.vbeActive && !this.vbePaused) {
      this.vbeExpectedStopReason = 'step';
      this.vbeCommandQueue.push('stepin');
    }
    this.sendResponse(request, {});
  }

  // -------------------------------------------------------------------------
  // Immediate Window / evaluate
  // -------------------------------------------------------------------------

  private async handleEvaluate(request: DapRequest, args: Record<string, unknown>): Promise<void> {
    const expression = typeof args.expression === 'string' ? args.expression : '';
    const context = typeof args.context === 'string' ? args.context : 'repl';

    if (this.runtime) {
      this.handleOfflineEvaluate(request, expression, args);
      return;
    }

    if (this.transport && this.vbeProject) {
      let helperResult: { ok: boolean; text: string } | undefined;
      if (this.vbePaused) {
        // 暂停时优先在调试辅助模块/帧内求值（简单变量、赋值、字面量）。
        helperResult = await this.requestVbeHelperEval(expression);
        if (helperResult.ok && !helperResult.text.startsWith('Error: ')) {
          this.sendResponse(request, { result: helperResult.text, variablesReference: 0 });
          return;
        }
      }
      // 非暂停态 / watch / hover / helper 不支持时转发到 VBE Immediate。
      try {
        const result = await this.transport.evalImmediate(this.vbeProject, expression);
        if (!result.ok) {
          throw new Error(result.errorDescription || `VBE immediate error${result.errorNumber !== undefined ? ` ${result.errorNumber}` : ''}`);
        }
        this.sendResponse(request, {
          result: result.output ?? '',
          ...(result.valueType ? { type: result.valueType } : {}),
          variablesReference: 0,
        });
        return;
      } catch (error) {
        if (this.vbePaused) {
          if (helperResult && (!helperResult.ok || helperResult.text.startsWith('Error: '))) {
            throw new Error(helperResult.text || errorMessage(error));
          }
          if (!helperResult) {
            helperResult = await this.requestVbeHelperEval(expression);
            if (helperResult.ok && !helperResult.text.startsWith('Error: ')) {
              this.sendResponse(request, { result: helperResult.text, variablesReference: 0 });
              return;
            }
          }
        }
        throw error;
      }
    }

    throw new Error('No active VBA debug session');
  }

  private requestVbeHelperEval(expression: string): Promise<{ ok: boolean; text: string }> {
    if (!this.vbePaused || !this.vbeEndpointUrl) {
      return Promise.resolve({ ok: false, text: 'VBE helper is not paused' });
    }
    const id = randomUUID();
    const clean = expression.replace(/[\r\n]+/g, ' ').trim();
    return new Promise(resolve => {
      const timer = setTimeout(() => {
        this.vbePendingEvals.delete(id);
        resolve({ ok: false, text: 'Timed out waiting for VBE debug helper' });
      }, VBE_EVAL_TIMEOUT_MS);
      this.vbePendingEvals.set(id, { resolve, timer });
      this.vbeCommandQueue.push(`eval|${id}|${clean}`);
    });
  }

  // -------------------------------------------------------------------------
  // VBE 调试路由
  // -------------------------------------------------------------------------

  private async resolveVbeTarget(
    transport: VbeBridgeTransport,
    config: vscode.DebugConfiguration,
  ): Promise<{ project: string; component: string; procedure: string } | undefined> {
    const projects = await transport.listProjects();
    let project = typeof config.project === 'string' && config.project.trim() ? config.project.trim() : undefined;
    let component = typeof config.component === 'string' && config.component.trim()
      ? config.component.trim()
      : typeof config.module === 'string' && config.module.trim() ? config.module.trim() : undefined;

    const editor = vscode.window.activeTextEditor;
    const activeDocument = editor?.document;
    if (activeDocument?.uri.scheme === 'vbe') {
      const parsed = parseVbeUri(activeDocument.uri.toString());
      if (parsed) {
        project ??= parsed.project;
        component ??= parsed.component;
      }
    } else if (activeDocument) {
      const activeBase = stripSourceExtension(path.basename(activeDocument.fileName || activeDocument.uri.fsPath)).toLowerCase();
      if (activeBase) {
        const owner = projects.find(item => item.components.some(candidate => candidate.name.toLowerCase() === activeBase));
        if (owner) {
          project ??= owner.name;
          const matched = owner.components.find(candidate => candidate.name.toLowerCase() === activeBase);
          if (matched) { component ??= matched.name; }
        }
      }
    }
    if (!project && component) {
      project = projects.find(item => item.components.some(candidate => candidate.name.toLowerCase() === component!.toLowerCase()))?.name;
    }
    if (!project && projects.length === 1) { project = projects[0]!.name; }
    if (!project) { project = projects[0]?.name; }
    if (!project) { return undefined; }
    const projectInfo = projects.find(item => item.name.toLowerCase() === project!.toLowerCase());
    if (!projectInfo) { return undefined; }

    if (!component && activeDocument) {
      let base: string | undefined;
      if (activeDocument.uri.scheme === 'vbe') {
        base = parseVbeUri(activeDocument.uri.toString())?.component;
      } else {
        base = stripSourceExtension(path.basename(activeDocument.fileName || activeDocument.uri.fsPath));
      }
      if (base && projectInfo.components.some(candidate => candidate.name.toLowerCase() === base!.toLowerCase())) {
        component = projectInfo.components.find(candidate => candidate.name.toLowerCase() === base!.toLowerCase())!.name;
      }
    }
    if (!component && typeof config.moduleName === 'string' && config.moduleName.trim()) {
      component = config.moduleName.trim();
    }
    if (!component) {
      const procedure = String(config.procedure ?? config.entry ?? config.macro ?? 'Main').toLowerCase();
      const match = projectInfo.components.find(candidate =>
        (candidate.procedures ?? []).some(proc => proc.name.toLowerCase() === procedure));
      if (match) { component = match.name; }
      else if (projectInfo.components.length === 1) { component = projectInfo.components[0]!.name; }
    }
    if (!component) { return undefined; }
    const matchedComponent = projectInfo.components.find(candidate => candidate.name.toLowerCase() === component!.toLowerCase());
    if (!matchedComponent) { return undefined; }
    const procedure = String(
      config.procedure ?? config.entry ?? config.macro ?? this.detectActiveProcedure() ?? 'Main',
    );
    return { project: projectInfo.name, component: matchedComponent.name, procedure };
  }

  private normalizeMacroArgs(): unknown[] | undefined {
    return Array.isArray(this.launchConfig.args) ? this.launchConfig.args : undefined;
  }

  private streamVbeMacroResult(result: VbeMacroResult): void {
    if (result.output) {
      this.sendOutput(result.output.endsWith('\n') ? result.output : `${result.output}\n`, result.ok ? 'stdout' : 'stderr');
    }
    if (!result.ok) {
      const number = result.errorNumber !== undefined ? ` ${result.errorNumber}` : '';
      this.sendOutput(`VBA error${number}: ${result.errorDescription ?? 'Macro execution failed'}\n`, 'stderr');
      return;
    }
    if (result.value !== undefined && result.value !== '') {
      this.sendOutput(`Return value: ${result.value}\n`, 'stdout');
    }
  }

  private async runVbeNoDebug(
    transport: VbeBridgeTransport,
    project: string,
    component: string,
    procedure: string,
  ): Promise<void> {
    try {
      const result = await transport.runMacro(project, component, procedure, this.normalizeMacroArgs());
      if (!this.vbeStoppedByUser) { this.streamVbeMacroResult(result); }
    } catch (error) {
      if (!this.vbeStoppedByUser) { this.sendOutput(`VBA error: ${errorMessage(error)}\n`, 'stderr'); }
    } finally {
      this.sendTerminated();
    }
  }

  private componentNameForSource(source: string, components: VbeComponentInfo[]): string | undefined {
    const trimmed = source.trim();
    if (/^vbe:/i.test(trimmed)) {
      try {
        const parsed = parseVbeUri(trimmed);
        if (parsed) {
          const match = components.find(item => item.name.toLowerCase() === parsed.component.toLowerCase());
          return match?.name ?? parsed.component;
        }
      } catch { /* fall through */ }
    }
    const base = stripSourceExtension(sourceBasename(trimmed)).toLowerCase();
    const direct = components.find(item => item.name.toLowerCase() === base);
    if (direct) { return direct.name; }
    const full = sourceBasename(trimmed).toLowerCase();
    const byExt = components.find(item => full === `${item.name.toLowerCase()}.bas`
      || full === `${item.name.toLowerCase()}.cls`
      || full === `${item.name.toLowerCase()}.frm`);
    return byExt?.name;
  }

  private async computeVbeHeaderLineCount(source: string): Promise<number> {
    if (/^vbe:/i.test(source)) { return 0; }
    if (!/\.(?:bas|cls|frm)$/i.test(source.trim())) { return 0; }
    try {
      const trimmed = source.trim();
      const uri = /^[a-zA-Z][a-zA-Z0-9+.-]*:/.test(trimmed) && !/^[a-zA-Z]:[\\/]/.test(trimmed)
        ? vscode.Uri.parse(trimmed)
        : vscode.Uri.file(trimmed);
      if (uri.scheme === 'vbe') { return 0; }
      const text = await this.readTextUri(uri);
      if (!text) { return 0; }
      const { header } = splitVbeHeadersAndBody(text);
      if (!header) { return 0; }
      return header.split(/\r\n|\n|\r/).length;
    } catch {
      return 0;
    }
  }

  private async ensureVbeHeaderOffset(source: string, componentName?: string): Promise<number> {
    const key = normalizeKey(source);
    let offset = this.vbeHeaderOffsetsBySource.get(key);
    if (offset === undefined) {
      offset = await this.computeVbeHeaderLineCount(source);
      this.vbeHeaderOffsetsBySource.set(key, offset);
    }
    const component = componentName ?? this.componentNameForSource(source, this.vbeComponents);
    if (component) {
      const componentKey = component.trim().toLowerCase();
      if (!this.vbeHeaderOffsetsByComponent.has(componentKey) || offset > 0) {
        this.vbeHeaderOffsetsByComponent.set(componentKey, offset);
      }
    }
    return offset;
  }

  private async cacheVbeHeaderOffsets(components: VbeComponentInfo[]): Promise<void> {
    const sources = new Set<string>();
    for (const entry of this.breakpointsBySource.values()) { sources.add(entry.source); }
    for (const key of ['file', 'program'] as const) {
      const value = this.launchConfig[key];
      if (typeof value === 'string' && value.trim()) { sources.add(value.trim()); }
    }
    const active = vscode.window.activeTextEditor?.document;
    if (active && active.uri.scheme !== 'vbe') {
      const fileName = active.fileName || active.uri.fsPath || '';
      if (/\.(?:bas|cls|frm)$/i.test(fileName)) { sources.add(fileName); }
    }
    for (const source of sources) {
      const component = this.componentNameForSource(source, components);
      await this.ensureVbeHeaderOffset(source, component);
    }
  }

  private vbeHeaderOffsetForComponent(componentName: string): number {
    return this.vbeHeaderOffsetsByComponent.get(componentName.trim().toLowerCase()) ?? 0;
  }

  private vbeHeaderOffsetForSource(source: string): number {
    const bySource = this.vbeHeaderOffsetsBySource.get(normalizeKey(source));
    if (bySource !== undefined) { return bySource; }
    const component = this.componentNameForSource(source, this.vbeComponents);
    return component ? this.vbeHeaderOffsetForComponent(component) : 0;
  }

  private vbeBodyLineToSourceLine(componentName: string, bodyLine: number): number {
    return Math.max(1, bodyLine + this.vbeHeaderOffsetForComponent(componentName));
  }

  private breakpointLinesByComponent(components: VbeComponentInfo[]): Map<string, number[]> {
    const result = new Map<string, number[]>();
    for (const entry of this.breakpointsBySource.values()) {
      const component = this.componentNameForSource(entry.source, components);
      if (!component) { continue; }
      const key = component.toLowerCase();
      const offset = this.vbeHeaderOffsetForSource(entry.source);
      const lines = result.get(key) ?? [];
      for (const line of entry.lines) {
        const bodyLine = line - offset;
        if (bodyLine >= 1) { lines.push(bodyLine); }
      }
      result.set(key, [...new Set(lines)].sort((a, b) => a - b));
    }
    return result;
  }

  private vbeBreakpointsCsv(): string {
    const entries: string[] = [];
    for (const entry of this.breakpointsBySource.values()) {
      const component = this.componentNameForSource(entry.source, this.vbeComponents);
      if (!component) { continue; }
      const offset = this.vbeHeaderOffsetForSource(entry.source);
      for (const line of entry.lines) {
        const bodyLine = line - offset;
        if (bodyLine >= 1) { entries.push(`${component}:${bodyLine}`); }
      }
    }
    return entries.join(',');
  }

  private findProject(projects: VbeProjectInfo[], projectName: string): VbeProjectInfo | undefined {
    return projects.find(item => item.name.toLowerCase() === projectName.toLowerCase());
  }

  private async startVbeInstrumentedDebug(
    transport: VbeBridgeTransport,
    project: string,
    component: string,
    procedure: string,
  ): Promise<void> {
    try {
      const endpointUrl = await this.startVbeHttpServer();
      const projects = await transport.listProjects();
      const projectInfo = this.findProject(projects, project);
      if (!projectInfo) { throw new Error(`VBE project not found: ${project}`); }
      const allComponents = projectInfo.components;
      this.vbeComponents = allComponents;
      const helperExisting = allComponents.find(item => item.name.toLowerCase() === HELPER_MODULE.toLowerCase());
      const candidates = allComponents.filter(item => item.name.toLowerCase() !== HELPER_MODULE.toLowerCase());
      await this.cacheVbeHeaderOffsets(allComponents);
      const breakpointLines = this.breakpointLinesByComponent(candidates);
      const instrumentAll = this.launchConfig.instrumentAllModules !== false;
      const stopOnEntry = this.launchConfig.stopOnEntry === true;

      // 先注入辅助模块，避免后续插入的探针在即时编译场景下找不到入口。
      const helperCode = buildVbeDebugHelperModule(endpointUrl, this.vbeAuthToken, stopOnEntry);
      if (helperExisting) {
        this.vbeHelperExisted = true;
        this.vbeHelperName = helperExisting.name;
        const originalHelper = await transport.getComponentCode(project, helperExisting.name);
        this.vbeHelperOriginalCode = originalHelper.code;
        this.vbeHelperInjected = true;
        await transport.setComponentCode(project, helperExisting.name, helperCode);
      } else {
        const added = await transport.addComponent(project, 'standard', HELPER_MODULE);
        this.vbeHelperName = added?.name || HELPER_MODULE;
        this.vbeHelperInjected = true;
        await transport.setComponentCode(project, this.vbeHelperName, helperCode);
      }

      for (const candidate of candidates) {
        const key = candidate.name.toLowerCase();
        const isTarget = key === component.toLowerCase();
        const lines = breakpointLines.get(key) ?? [];
        const shouldInstrument = isTarget || lines.length > 0
          || (instrumentAll && candidate.kind !== 'form');
        if (!shouldInstrument) { continue; }
        const original = await transport.getComponentCode(project, candidate.name);
        this.vbeOriginalComponents.set(candidate.name, original.code);
        const instrumentation = instrumentModuleForVbeDebug(
          original.code,
          candidate.name,
          lines,
          endpointUrl,
          this.vbeAuthToken,
        );
        await transport.setComponentCode(project, candidate.name, instrumentation.instrumentedCode);
      }

      this.vbeActive = true;
      this.vbeStoppedByUser = false;
      this.vbeExpectedStopReason = stopOnEntry ? 'entry' : 'breakpoint';
      this.vbeHelperTerminated = false;
      this.terminatedSent = false;

      this.vbeRunDone = (async () => {
        try {
          const result = await transport.runMacro(project, component, procedure, this.normalizeMacroArgs());
          if (!this.vbeStoppedByUser) { this.streamVbeMacroResult(result); }
        } catch (error) {
          if (!this.vbeStoppedByUser) { this.sendOutput(`VBA error: ${errorMessage(error)}\n`, 'stderr'); }
        } finally {
          this.vbeActive = false;
          this.vbePaused = undefined;
          this.vbeFramesCache = undefined;
          await this.cleanupVbeResources();
          await this.closeVbeServer();
          this.sendTerminated();
        }
      })();
    } catch (error) {
      this.sendOutput(`VBAdminx VBE debug setup failed: ${errorMessage(error)}\n`, 'stderr');
      await this.cleanupVbeResources();
      await this.closeVbeServer();
      this.sendTerminated();
    }
  }

  private async restoreVbeBackups(): Promise<boolean> {
    const transport = this.transport;
    const project = this.vbeProject;
    if (!transport || !project) { return true; }
    let allRestored = true;
    for (const [componentName, originalCode] of [...this.vbeOriginalComponents.entries()]) {
      try {
        await transport.setComponentCode(project, componentName, originalCode);
        this.vbeOriginalComponents.delete(componentName);
      } catch (error) {
        allRestored = false;
        this.sendOutput(`VBAdminx: 恢复 VBE 模块 ${componentName} 失败，保留备份以便重试：${errorMessage(error)}\n`, 'stderr');
      }
    }
    try {
      if (this.vbeHelperExisted) {
        if (this.vbeHelperOriginalCode === undefined) {
          allRestored = false;
          this.sendOutput('VBAdminx: 缺少 VBE 调试辅助模块的原始备份，无法恢复。\n', 'stderr');
        } else {
          await transport.setComponentCode(project, this.vbeHelperName, this.vbeHelperOriginalCode);
          this.vbeHelperExisted = false;
          this.vbeHelperInjected = false;
          this.vbeHelperOriginalCode = undefined;
        }
      } else if (this.vbeHelperInjected) {
        await transport.removeComponent(project, this.vbeHelperName);
        this.vbeHelperExisted = false;
        this.vbeHelperInjected = false;
        this.vbeHelperOriginalCode = undefined;
      }
    } catch (error) {
      allRestored = false;
      this.sendOutput(`VBAdminx: 清理 VBE 调试辅助模块失败，保留备份以便重试：${errorMessage(error)}\n`, 'stderr');
    }
    return allRestored;
  }

  private async cleanupVbeResources(): Promise<void> {
    if (this.vbeCleanupPromise) { return this.vbeCleanupPromise; }
    const run = (async (): Promise<boolean> => {
      try {
        return await this.restoreVbeBackups();
      } catch (error) {
        this.sendOutput(`VBAdminx: VBE 资源清理异常：${errorMessage(error)}\n`, 'stderr');
        return false;
      }
    })();
    let cleanupPromise: Promise<void>;
    cleanupPromise = run.then(ok => {
      if (!ok && this.vbeCleanupPromise === cleanupPromise) {
        this.vbeCleanupPromise = undefined;
      }
    });
    this.vbeCleanupPromise = cleanupPromise;
    return cleanupPromise;
  }

  private async startVbeHttpServer(): Promise<string> {
    if (this.vbeServer && this.vbeEndpointUrl) { return this.vbeEndpointUrl; }
    const server = http.createServer((req, res) => {
      void this.handleVbeHttpRequest(req, res);
    });
    await new Promise<void>((resolve, reject) => {
      const onError = (error: Error): void => {
        server.removeListener('listening', onListening);
        reject(error);
      };
      const onListening = (): void => {
        server.removeListener('error', onError);
        resolve();
      };
      server.once('error', onError);
      server.once('listening', onListening);
      server.listen(0, '127.0.0.1');
    });
    const address = server.address() as AddressInfo | null;
    if (!address || typeof address === 'string') {
      server.close();
      throw new Error('Failed to bind local VBE debug controller');
    }
    this.vbeServer = server;
    this.vbeEndpointUrl = `http://127.0.0.1:${address.port}`;
    return this.vbeEndpointUrl;
  }

  private async closeVbeServer(): Promise<void> {
    for (const [id, pending] of this.vbePendingEvals) {
      clearTimeout(pending.timer);
      pending.resolve({ ok: false, text: 'VBE debug session closed' });
      this.vbePendingEvals.delete(id);
    }
    const server = this.vbeServer;
    this.vbeServer = undefined;
    this.vbeEndpointUrl = undefined;
    if (!server) { return; }
    await new Promise<void>(resolve => {
      try { server.close(() => resolve()); } catch { resolve(); }
    });
  }

  private isVbeRequestAuthorized(req: http.IncomingMessage, url: URL): boolean {
    const header = req.headers['x-vbadminx-debug-token'];
    const headerToken = Array.isArray(header) ? header[0] : header;
    const provided = (typeof headerToken === 'string' && headerToken) || url.searchParams.get('token') || '';
    const expected = this.vbeAuthToken;
    if (!provided || !expected) { return false; }
    const providedBuffer = Buffer.from(provided, 'utf8');
    const expectedBuffer = Buffer.from(expected, 'utf8');
    if (providedBuffer.length !== expectedBuffer.length) { return false; }
    return timingSafeEqual(providedBuffer, expectedBuffer);
  }

  private async handleVbeHttpRequest(req: http.IncomingMessage, res: http.ServerResponse): Promise<void> {
    let url: URL;
    try {
      url = new URL(req.url ?? '/', 'http://127.0.0.1');
    } catch {
      res.writeHead(400);
      res.end();
      return;
    }
    if ((req.method === 'GET' && url.pathname === '/poll') || (req.method === 'POST' && url.pathname === '/event')) {
      if (!this.isVbeRequestAuthorized(req, url)) {
        res.writeHead(401, { 'content-type': 'application/json' });
        res.end('{"error":"unauthorized"}');
        return;
      }
    }
    if (req.method === 'GET' && url.pathname === '/poll') {
      const noCacheHeaders = {
        'cache-control': 'no-store, no-cache, must-revalidate',
        pragma: 'no-cache',
        expires: '0',
      };
      const command = this.vbeCommandQueue.shift();
      if (command !== undefined) {
        res.writeHead(200, { 'content-type': 'text/plain; charset=utf-8', ...noCacheHeaders });
        res.end(command);
      } else {
        res.writeHead(204, noCacheHeaders);
        res.end();
      }
      return;
    }
    if (req.method === 'POST' && url.pathname === '/event') {
      const chunks: Buffer[] = [];
      let size = 0;
      req.on('data', (chunk: Buffer) => {
        size += chunk.length;
        if (size > MAX_EVENT_BODY_BYTES) {
          req.destroy();
          return;
        }
        chunks.push(chunk);
      });
      req.on('end', () => {
        try {
          const event = JSON.parse(Buffer.concat(chunks).toString('utf8')) as Record<string, unknown>;
          this.handleVbeHelperEvent(event);
          res.writeHead(200, { 'content-type': 'application/json' });
          res.end('{}');
        } catch {
          res.writeHead(400, { 'content-type': 'application/json' });
          res.end('{}');
        }
      });
      return;
    }
    res.writeHead(404);
    res.end();
  }

  private handleVbeHelperEvent(event: Record<string, unknown>): void {
    const type = String(event.type ?? '');
    if (type === 'paused') {
      if (this.stopping || this.vbeStoppedByUser) { return; }
      const moduleName = String(event.module ?? '');
      const lineValue = Number(event.line ?? 1);
      const bodyLine = Number.isFinite(lineValue) && lineValue >= 1 ? Math.floor(lineValue) : 1;
      const line = this.vbeBodyLineToSourceLine(moduleName, bodyLine);
      const procedure = typeof event.procedure === 'string' && event.procedure ? event.procedure : undefined;
      const locals: VbeLocalInfo[] = [];
      if (Array.isArray(event.locals)) {
        for (const raw of event.locals as unknown[]) {
          if (!raw || typeof raw !== 'object') { continue; }
          const item = raw as Record<string, unknown>;
          locals.push({
            name: String(item.name ?? ''),
            value: String(item.value ?? ''),
            type: typeof item.type === 'string' ? item.type : undefined,
          });
        }
      }
      const stack: string[] = [];
      if (Array.isArray(event.stack)) {
        for (const raw of event.stack as unknown[]) {
          stack.push(typeof raw === 'string' ? raw : JSON.stringify(raw));
        }
      }
      this.vbePaused = { module: moduleName, line, procedure, locals, stack };
      this.vbeFramesCache = undefined;
      this.vbeLocalsRefs.clear();
      this.vbeRefFrames.clear();
      const reason: 'breakpoint' | 'step' | 'entry' = this.vbeExpectedStopReason;
      const proc = (procedure ?? '').trim();
      const targetName = proc ? (proc.includes('.') ? proc : `${moduleName}.${proc}`) : moduleName;
      const description = `Paused at ${targetName}:${line}`;
      this.sendEvent('stopped', {
        reason,
        description,
        text: description,
        threadId: THREAD_ID,
        allThreadsStopped: true,
      });
      return;
    }
    if (type === 'evalResult') {
      const id = String(event.id ?? '');
      const pending = this.vbePendingEvals.get(id);
      if (pending) {
        clearTimeout(pending.timer);
        this.vbePendingEvals.delete(id);
        pending.resolve({ ok: event.ok !== false, text: String(event.text ?? '') });
      }
      return;
    }
    if (type === 'output') {
      this.sendOutput(String(event.text ?? ''), event.category === 'stderr' ? 'stderr' : 'stdout');
      return;
    }
    if (type === 'terminated') {
      this.vbeHelperTerminated = true;
      for (const waiter of [...this.vbeTerminatedWaiters]) { waiter(); }
      return;
    }
    if (type === 'ready') { return; }
  }

  // -------------------------------------------------------------------------
  // 终止与清理
  // -------------------------------------------------------------------------

  private waitForVbeHelperTerminated(timeoutMs: number): Promise<boolean> {
    if (this.vbeHelperTerminated) { return Promise.resolve(true); }
    return new Promise<boolean>(resolve => {
      let timer: ReturnType<typeof setTimeout> | undefined;
      const finish = (): void => {
        if (timer !== undefined) { clearTimeout(timer); }
        const index = this.vbeTerminatedWaiters.indexOf(finish);
        if (index >= 0) { this.vbeTerminatedWaiters.splice(index, 1); }
        resolve(this.vbeHelperTerminated);
      };
      timer = setTimeout(finish, timeoutMs);
      if (typeof timer === 'object' && typeof (timer as { unref?: () => void }).unref === 'function') {
        (timer as { unref: () => void }).unref();
      }
      this.vbeTerminatedWaiters.push(finish);
    });
  }

  private async stopAndCleanup(): Promise<void> {
    this.stopping = true;
    if (this.runtime) {
      this.runtime.cancel();
      this.runtimeOutputSub?.dispose();
      this.runtimeOutputSub = undefined;
      this.runtime = undefined;
    }
    this.vbeStoppedByUser = true;
    const hasVbeResources = this.vbeActive || this.vbePaused || this.vbeRunDone !== undefined
      || this.vbeHelperInjected || this.vbeOriginalComponents.size > 0;
    if (hasVbeResources) {
      if (this.vbeActive || this.vbePaused || this.vbeRunDone) {
        this.vbeCommandQueue.push('stop');
        const helperTerminated = await this.waitForVbeHelperTerminated(VBE_SHUTDOWN_WAIT_MS);
        if (!helperTerminated && this.vbeRunDone) {
          await Promise.race([this.vbeRunDone.catch(() => undefined), delay(VBE_SHUTDOWN_WAIT_MS)]);
        }
      }
      await this.cleanupVbeResources();
      await this.closeVbeServer();
    }
    this.vbePaused = undefined;
    this.vbeFramesCache = undefined;
    this.sendTerminated();
  }

  dispose(): void {
    if (this.disposed) { return; }
    this.disposed = true;
    this.runtime?.cancel();
    this.runtimeOutputSub?.dispose();
    this.runtimeOutputSub = undefined;
    this.runtime = undefined;
    for (const [id, pending] of this.vbePendingEvals) {
      clearTimeout(pending.timer);
      pending.resolve({ ok: false, text: 'Debug session disposed' });
      this.vbePendingEvals.delete(id);
    }
    const server = this.vbeServer;
    this.vbeServer = undefined;
    this.vbeEndpointUrl = undefined;
    if (server) {
      try { server.close(); } catch { /* ignore */ }
    }
    void this.cleanupVbeResources();
    this.emitter.dispose();
  }
}

// ---------------------------------------------------------------------------
// 调试配置提供器
// ---------------------------------------------------------------------------

export class VbaDebugConfigurationProvider implements vscode.DebugConfigurationProvider {
  provideDebugConfigurations(_folder: vscode.WorkspaceFolder | undefined, _token?: vscode.CancellationToken): vscode.DebugConfiguration[] {
    return [
      {
        type: DEBUG_TYPE,
        request: 'launch',
        name: 'Debug VBA Macro',
        procedure: 'Main',
        stopOnEntry: false,
        noDebug: false,
      },
      {
        type: DEBUG_TYPE,
        request: 'launch',
        name: 'Run VBA Macro',
        procedure: 'Main',
        noDebug: true,
      },
      {
        type: DEBUG_TYPE,
        request: 'attach',
        name: 'Attach VBE (Instrumented Debug)',
        procedure: 'Main',
        stopOnEntry: false,
        noDebug: false,
        useVbeInstrumentation: true,
      },
    ];
  }

  resolveDebugConfiguration(
    _folder: vscode.WorkspaceFolder | undefined,
    debugConfiguration: vscode.DebugConfiguration,
    _token?: vscode.CancellationToken,
  ): vscode.DebugConfiguration {
    const config: vscode.DebugConfiguration = { ...debugConfiguration };
    if (!config.type && !config.request && !config.name) {
      config.type = DEBUG_TYPE;
      config.request = 'launch';
      config.name = 'Debug VBA Macro';
    }
    if (!config.type) { config.type = DEBUG_TYPE; }
    if (!config.request) { config.request = 'launch'; }
    if (!config.name) { config.name = config.request === 'attach' ? 'Attach VBE' : 'Debug VBA Macro'; }

    const editor = vscode.window.activeTextEditor;
    const document = editor?.document;
    const isVbaDocument = document !== undefined && (
      document.languageId === 'vba'
      || /\.(bas|cls|frm)$/i.test(document.fileName)
      || document.uri.scheme === 'vbe'
    );
    if (isVbaDocument && document) {
      if (document.uri.scheme === 'vbe') {
        const parsed = parseVbeUri(document.uri.toString());
        if (parsed) {
          if (!config.project) { config.project = parsed.project; }
          if (!config.component && !config.module) { config.component = parsed.component; }
        }
      } else if (!config.file && !config.program) {
        config.file = document.uri.fsPath;
      }
      if (!config.procedure && !config.entry && !config.macro && editor) {
        try {
          const detected = findProcedureAtLine(document.getText(), editor.selection.active.line + 1);
          if (detected) { config.procedure = detected; }
        } catch { /* fall through to default */ }
      }
    }
    if (!config.procedure && typeof config.entry === 'string') { config.procedure = config.entry; }
    if (!config.procedure && typeof config.macro === 'string') { config.procedure = config.macro; }
    if (!config.procedure) { config.procedure = 'Main'; }
    if (config.request === 'launch' && config.stopOnEntry === undefined) { config.stopOnEntry = false; }
    return config;
  }
}

// ---------------------------------------------------------------------------
// 注册入口与命令
// ---------------------------------------------------------------------------

async function startMacroFromActive(mode: 'run' | 'debug', transportGetter: () => VbeBridgeTransport | undefined): Promise<void> {
  const editor = vscode.window.activeTextEditor;
  const transport = transportGetter();
  const config: vscode.DebugConfiguration = {
    type: DEBUG_TYPE,
    request: mode === 'debug' && transport ? 'attach' : 'launch',
    name: mode === 'run' ? 'Run VBA Macro' : 'Debug VBA Macro',
    procedure: 'Main',
    stopOnEntry: false,
    noDebug: mode === 'run',
  };
  if (editor?.document) {
    const document = editor.document;
    if (document.uri.scheme === 'vbe') {
      const parsed = parseVbeUri(document.uri.toString());
      if (parsed) {
        config.project = parsed.project;
        config.component = parsed.component;
      }
    } else if (document.languageId === 'vba' || /\.(bas|cls|frm)$/i.test(document.fileName)) {
      config.file = document.uri.fsPath;
    }
    try {
      const detected = findProcedureAtLine(document.getText(), editor.selection.active.line + 1);
      if (detected) { config.procedure = detected; }
    } catch { /* default Main */ }
  }
  const folder = vscode.workspace.workspaceFolders?.[0];
  const started = await vscode.debug.startDebugging(folder, config);
  if (!started) {
    void vscode.window.showWarningMessage('VBAdminx: 无法启动 VBA 调试会话。');
  }
}

export function registerVbaDebugging(
  context: vscode.ExtensionContext,
  deps?: VbaDebugDepsSource,
): vscode.Disposable {
  const transportGetter = makeTransportGetter(deps);
  const factory: vscode.DebugAdapterDescriptorFactory = {
    createDebugAdapterDescriptor: () => new vscode.DebugAdapterInlineImplementation(
      new VbaDebugSession({ getTransport: transportGetter }),
    ),
  };
  const provider = new VbaDebugConfigurationProvider();

  const runCommand = vscode.commands.registerCommand('vbadminx.runMacro', async () => {
    await startMacroFromActive('run', transportGetter);
  });
  const debugCommand = vscode.commands.registerCommand('vbadminx.debugMacro', async () => {
    await startMacroFromActive('debug', transportGetter);
  });
  const immediateCommand = vscode.commands.registerCommand('vbadminx.openImmediateWindow', async () => {
    try {
      await vscode.commands.executeCommand('workbench.debug.action.focusRepl');
    } catch {
      try {
        await vscode.commands.executeCommand('workbench.action.debug.showDebugConsole');
      } catch {
        void vscode.window.showInformationMessage('请打开调试控制台（Debug Console）使用 VBA 立即窗口。');
      }
    }
  });

  const registration = vscode.Disposable.from(
    vscode.debug.registerDebugAdapterDescriptorFactory(DEBUG_TYPE, factory),
    vscode.debug.registerDebugConfigurationProvider(DEBUG_TYPE, provider),
    runCommand,
    debugCommand,
    immediateCommand,
  );
  context.subscriptions.push(registration);
  return registration;
}
