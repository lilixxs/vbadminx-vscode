import { spawn, type ChildProcessWithoutNullStreams } from 'node:child_process';
import { existsSync } from 'node:fs';
import path from 'node:path';
import type * as vscode from 'vscode';
import {
  buildVbeUri,
  kindToExtension,
  vbeTypeToKind,
  type VbeBridgeEvent,
  type VbeBridgeTransport,
  type VbeComponentCodeResult,
  type VbeComponentInfo,
  type VbeComponentKind,
  type VbeConnectOptions,
  type VbeConnectResult,
  type VbeConnectionStatus,
  type VbeFormControlInfo,
  type VbeFormDesignerSnapshot,
  type VbeImmediateResult,
  type VbeMacroResult,
  type VbePollChange,
  type VbeProcedureInfo,
  type VbeProjectInfo,
  type VbeReferenceInfo,
  type VbeWindowCapture,
} from './types';

/* -------------------------------------------------------------------------- */
/* Small shared helpers                                                       */
/* -------------------------------------------------------------------------- */

export interface DisposableLike {
  dispose(): void;
}

export class SimpleEventEmitter<T> {
  private readonly listeners = new Set<(value: T) => void>();

  readonly event = (listener: (value: T) => void): DisposableLike => {
    this.listeners.add(listener);
    return {
      dispose: () => {
        this.listeners.delete(listener);
      },
    };
  };

  fire(value: T): void {
    for (const listener of [...this.listeners]) {
      try {
        listener(value);
      } catch {
        // Listener failures must never break the bridge or another listener.
      }
    }
  }

  dispose(): void {
    this.listeners.clear();
  }
}

export function errorMessage(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}

export class VbeBridgeError extends Error {
  readonly command?: string;
  readonly remoteType?: string;

  constructor(message: string, command?: string, remoteType?: string) {
    super(message);
    this.name = 'VbeBridgeError';
    this.command = command;
    this.remoteType = remoteType;
  }
}

function asArray<T>(value: unknown): T[] {
  if (Array.isArray(value)) {
    return value as T[];
  }
  if (value === null || value === undefined) {
    return [];
  }
  return [value as T];
}

function asString(value: unknown, fallback = ''): string {
  if (typeof value === 'string') {
    return value;
  }
  if (value === null || value === undefined) {
    return fallback;
  }
  return String(value);
}

function asNumber(value: unknown, fallback = 0): number {
  if (typeof value === 'number' && Number.isFinite(value)) {
    return value;
  }
  const parsed = Number(value);
  return Number.isFinite(parsed) ? parsed : fallback;
}

function asBoolean(value: unknown, fallback = false): boolean {
  if (typeof value === 'boolean') {
    return value;
  }
  if (typeof value === 'number') {
    return value !== 0;
  }
  if (typeof value === 'string') {
    const normalized = value.trim().toLowerCase();
    if (normalized === 'true' || normalized === '-1' || normalized === '1') {
      return true;
    }
    if (normalized === 'false' || normalized === '0' || normalized === '') {
      return false;
    }
  }
  return fallback;
}

const COMPONENT_KINDS: readonly VbeComponentKind[] = ['standard', 'class', 'document', 'form'];

function asComponentKind(value: unknown, fallback: VbeComponentKind): VbeComponentKind {
  if (typeof value === 'string' && (COMPONENT_KINDS as readonly string[]).includes(value)) {
    return value as VbeComponentKind;
  }
  return fallback;
}

/* -------------------------------------------------------------------------- */
/* Normalizers for NDJSON payloads coming from PowerShell                     */
/* -------------------------------------------------------------------------- */

function normalizeProcedure(value: unknown): VbeProcedureInfo {
  const raw = (value ?? {}) as Record<string, unknown>;
  const kindValue = raw['kind'];
  const kind: VbeProcedureInfo['kind'] =
    kindValue === 'function' ? 'function' : kindValue === 'property' ? 'property' : 'sub';
  return {
    name: asString(raw['name']),
    kind,
    startLine: asNumber(raw['startLine']),
    lineCount: asNumber(raw['lineCount']),
  };
}

export function normalizeComponentInfo(value: unknown): VbeComponentInfo {
  const raw = (value ?? {}) as Record<string, unknown>;
  const vbeType = asNumber(raw['vbeType'], 1);
  const kind = asComponentKind(raw['kind'], vbeTypeToKind(vbeType));
  const info: VbeComponentInfo = {
    name: asString(raw['name']),
    kind,
    vbeType,
    lineCount: asNumber(raw['lineCount']),
  };
  if (raw['sheetName'] !== undefined && raw['sheetName'] !== null) {
    info.sheetName = asString(raw['sheetName']);
  }
  if (raw['sheetVisible'] !== undefined && raw['sheetVisible'] !== null) {
    info.sheetVisible = asNumber(raw['sheetVisible']);
  }
  if (typeof raw['codeHash'] === 'string') {
    info.codeHash = raw['codeHash'];
  }
  if (typeof raw['designerHash'] === 'string' && raw['designerHash']) {
    info.designerHash = raw['designerHash'];
  }
  if (typeof raw['hasOpenDesigner'] === 'boolean') {
    info.hasOpenDesigner = raw['hasOpenDesigner'];
  }
  if (typeof raw['hasOpenCodePane'] === 'boolean') {
    info.hasOpenCodePane = raw['hasOpenCodePane'];
  }
  if (raw['procedures'] !== undefined) {
    info.procedures = asArray<unknown>(raw['procedures']).map(normalizeProcedure);
  }
  return info;
}

function normalizeReference(value: unknown): VbeReferenceInfo {
  const raw = (value ?? {}) as Record<string, unknown>;
  return {
    name: asString(raw['name']),
    description: asString(raw['description']),
    guid: asString(raw['guid']),
    major: asNumber(raw['major']),
    minor: asNumber(raw['minor']),
    fullPath: asString(raw['fullPath']),
    isBroken: asBoolean(raw['isBroken'], false),
    builtIn: asBoolean(raw['builtIn'], false),
  };
}

export function normalizeProjectInfo(value: unknown): VbeProjectInfo {
  const raw = (value ?? {}) as Record<string, unknown>;
  return {
    name: asString(raw['name']),
    fileName: asString(raw['fileName']),
    protection: asNumber(raw['protection'], 0),
    components: asArray<unknown>(raw['components']).map(normalizeComponentInfo),
    references: asArray<unknown>(raw['references']).map(normalizeReference),
  };
}

export function normalizeProjects(value: unknown): VbeProjectInfo[] {
  return asArray<unknown>(value).map(normalizeProjectInfo);
}

function normalizePollChange(value: unknown): VbePollChange | undefined {
  const raw = (value ?? {}) as Record<string, unknown>;
  const kind = raw['kind'];
  if (
    kind !== 'codeChanged'
    && kind !== 'designerChanged'
    && kind !== 'componentAdded'
    && kind !== 'componentRemoved'
    && kind !== 'projectStructureChanged'
  ) {
    return undefined;
  }
  const change: VbePollChange = {
    kind,
    project: asString(raw['project']),
  };
  if (raw['component'] !== undefined) {
    change.component = asString(raw['component']);
  }
  if (raw['componentKind'] !== undefined) {
    change.componentKind = asComponentKind(raw['componentKind'], vbeTypeToKind(asNumber(raw['vbeType'], 1)));
  } else if (raw['vbeType'] !== undefined) {
    change.componentKind = vbeTypeToKind(asNumber(raw['vbeType'], 1));
  }
  if (typeof raw['code'] === 'string') {
    change.code = raw['code'];
  }
  if (typeof raw['codeHash'] === 'string') {
    change.codeHash = raw['codeHash'];
  }
  if (typeof raw['designerHash'] === 'string') {
    change.designerHash = raw['designerHash'];
  }
  return change;
}

function normalizeControlInfo(value: unknown): VbeFormControlInfo {
  const raw = (value ?? {}) as Record<string, unknown>;
  const info: VbeFormControlInfo = {
    name: asString(raw['name']),
    type: asString(raw['type'], 'Unknown'),
    leftPt: asNumber(raw['leftPt']),
    topPt: asNumber(raw['topPt']),
    widthPt: asNumber(raw['widthPt']),
    heightPt: asNumber(raw['heightPt']),
    visible: asBoolean(raw['visible'], true),
    enabled: asBoolean(raw['enabled'], true),
    tabIndex: asNumber(raw['tabIndex']),
  };
  if (typeof raw['progId'] === 'string') { info.progId = raw['progId']; }
  if (raw['caption'] !== undefined) { info.caption = asString(raw['caption']); }
  if (raw['text'] !== undefined) { info.text = asString(raw['text']); }
  if (raw['value'] !== undefined) { info.value = asString(raw['value']); }
  if (raw['backColor'] !== undefined) { info.backColor = asNumber(raw['backColor']); }
  if (raw['foreColor'] !== undefined) { info.foreColor = asNumber(raw['foreColor']); }
  if (raw['fontName'] !== undefined) { info.fontName = asString(raw['fontName']); }
  if (raw['fontSize'] !== undefined) { info.fontSize = asNumber(raw['fontSize']); }
  if (raw['fontBold'] !== undefined) { info.fontBold = asBoolean(raw['fontBold']); }
  if (raw['fontItalic'] !== undefined) { info.fontItalic = asBoolean(raw['fontItalic']); }
  return info;
}

function normalizeFormDesignerSnapshot(value: unknown): VbeFormDesignerSnapshot {
  const raw = (value ?? {}) as Record<string, unknown>;
  const snapshot: VbeFormDesignerSnapshot = {
    project: asString(raw['project']),
    component: asString(raw['component']),
    caption: asString(raw['caption']),
    widthPt: asNumber(raw['widthPt']),
    heightPt: asNumber(raw['heightPt']),
    designerHash: asString(raw['designerHash']),
    controls: asArray<unknown>(raw['controls']).map(normalizeControlInfo),
  };
  if (raw['backColor'] !== undefined) { snapshot.backColor = asNumber(raw['backColor']); }
  if (raw['foreColor'] !== undefined) { snapshot.foreColor = asNumber(raw['foreColor']); }
  if (raw['hwnd'] !== undefined) { snapshot.hwnd = asNumber(raw['hwnd']); }
  return snapshot;
}

function normalizeComponentCodeResult(value: unknown): VbeComponentCodeResult {
  const raw = (value ?? {}) as Record<string, unknown>;
  const vbeType = asNumber(raw['vbeType'], 1);
  return {
    project: asString(raw['project']),
    component: asString(raw['component']),
    kind: asComponentKind(raw['kind'], vbeTypeToKind(vbeType)),
    vbeType,
    code: asString(raw['code']),
    codeHash: asString(raw['codeHash']),
  };
}

function normalizeWindowCapture(value: unknown): VbeWindowCapture {
  const raw = (value ?? {}) as Record<string, unknown>;
  const target = raw['target'] === 'main' ? 'main' : 'designer';
  return {
    target,
    hwnd: asNumber(raw['hwnd']),
    title: asString(raw['title']),
    width: asNumber(raw['width']),
    height: asNumber(raw['height']),
    pngBase64: asString(raw['pngBase64']),
  };
}

/* -------------------------------------------------------------------------- */
/* PowerShell NDJSON transport                                                */
/* -------------------------------------------------------------------------- */

export interface PowerShellTransportOptions {
  /** Path to scripts/vbe-bridge.ps1. Defaults to resolving from the extension layout. */
  scriptPath?: string;
  /** Optional extension root used to locate scripts/vbe-bridge.ps1. */
  extensionPath?: string;
  /** Path to powershell.exe; defaults to Windows PowerShell 5.1 under SystemRoot. */
  powershellPath?: string;
  requestTimeoutMs?: number;
  connectTimeoutMs?: number;
  macroTimeoutMs?: number;
  evalTimeoutMs?: number;
  pollTimeoutMs?: number;
  /** Receives diagnostics written to stderr by the PowerShell worker. */
  logger?: (line: string) => void;
  env?: NodeJS.ProcessEnv;
}

export interface VbeRequestOptions {
  timeoutMs?: number;
  signal?: AbortSignal;
}

interface PendingRequest {
  id: number;
  command: string;
  resolve(value: unknown): void;
  reject(reason: unknown): void;
  timer?: ReturnType<typeof setTimeout>;
  removeAbortListener?: () => void;
  settled: boolean;
}

const DEFAULT_REQUEST_TIMEOUT_MS = 30_000;
const DEFAULT_CONNECT_TIMEOUT_MS = 60_000;
const DEFAULT_MACRO_TIMEOUT_MS = 120_000;
const DEFAULT_EVAL_TIMEOUT_MS = 60_000;
const DEFAULT_POLL_TIMEOUT_MS = 30_000;
const DEFAULT_POLL_INTERVAL_MS = 1_500;

export function resolveBridgeScriptPath(extensionPath?: string): string {
  const candidates: string[] = [];
  if (extensionPath) {
    candidates.push(path.join(extensionPath, 'scripts', 'vbe-bridge.ps1'));
  }
  // Works from src/vbe/bridge.ts, dist/vbe/bridge.js, and dist/extension.bundle.js.
  candidates.push(
    path.resolve(__dirname, '..', '..', 'scripts', 'vbe-bridge.ps1'),
    path.resolve(__dirname, '..', 'scripts', 'vbe-bridge.ps1'),
    path.resolve(__dirname, '..', '..', '..', 'scripts', 'vbe-bridge.ps1'),
    path.join(process.cwd(), 'scripts', 'vbe-bridge.ps1'),
  );
  for (const candidate of candidates) {
    if (existsSync(candidate)) {
      return candidate;
    }
  }
  return candidates[0]!;
}

function defaultPowerShellPath(): string {
  const systemRoot = process.env['SystemRoot'] ?? process.env['windir'] ?? 'C:\\Windows';
  const bundled = path.join(systemRoot, 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe');
  try {
    return existsSync(bundled) ? bundled : 'powershell.exe';
  } catch {
    return 'powershell.exe';
  }
}

function createAbortError(): Error {
  const error = new Error('VBE 桥命令已取消。');
  error.name = 'AbortError';
  return error;
}

export class PowerShellVbeTransport implements VbeBridgeTransport {
  private readonly scriptPath: string;
  private readonly powershellPath: string;
  private readonly requestTimeoutMs: number;
  private readonly connectTimeoutMs: number;
  private readonly macroTimeoutMs: number;
  private readonly evalTimeoutMs: number;
  private readonly pollTimeoutMs: number;
  private readonly logger?: (line: string) => void;
  private readonly env?: NodeJS.ProcessEnv;
  private readonly emitter = new SimpleEventEmitter<VbeBridgeEvent>();
  private readonly pending = new Map<number, PendingRequest>();

  private child: ChildProcessWithoutNullStreams | undefined;
  private stdoutBuffer = '';
  private stderrTail = '';
  private nextId = 1;
  private connected = false;
  private disposed = false;
  private closing = false;

  constructor(options: PowerShellTransportOptions = {}) {
    if (process.platform !== 'win32') {
      throw new Error(
        'PowerShellVbeTransport 仅在 Windows 上可用（需要 Excel COM 与 Windows PowerShell 5.1）。'
        + '非 Windows 环境请注入自定义 VbeBridgeTransport。 / PowerShellVbeTransport is only supported on Windows; '
        + 'inject a custom VbeBridgeTransport instead.',
      );
    }
    this.scriptPath = options.scriptPath ?? resolveBridgeScriptPath(options.extensionPath);
    this.powershellPath = options.powershellPath ?? defaultPowerShellPath();
    this.requestTimeoutMs = options.requestTimeoutMs ?? DEFAULT_REQUEST_TIMEOUT_MS;
    this.connectTimeoutMs = options.connectTimeoutMs ?? DEFAULT_CONNECT_TIMEOUT_MS;
    this.macroTimeoutMs = options.macroTimeoutMs ?? DEFAULT_MACRO_TIMEOUT_MS;
    this.evalTimeoutMs = options.evalTimeoutMs ?? DEFAULT_EVAL_TIMEOUT_MS;
    this.pollTimeoutMs = options.pollTimeoutMs ?? DEFAULT_POLL_TIMEOUT_MS;
    this.logger = options.logger;
    this.env = options.env;
  }

  onEvent(listener: (event: VbeBridgeEvent) => void): DisposableLike {
    return this.emitter.event(listener);
  }

  /**
   * Low-level request with explicit timeout and optional AbortSignal cancellation.
   * Public so commands/tests can issue custom bridge commands without bypassing
   * the lifecycle and pending-request bookkeeping.
   */
  request<T = unknown>(
    command: string,
    params: Record<string, unknown> = {},
    options: VbeRequestOptions = {},
  ): Promise<T> {
    if (this.disposed) {
      return Promise.reject(new VbeBridgeError('VBE 桥已关闭。', command));
    }
    if (options.signal?.aborted) {
      return Promise.reject(createAbortError());
    }
    let child: ChildProcessWithoutNullStreams;
    try {
      child = this.ensureWorker();
    } catch (error) {
      return Promise.reject(error);
    }

    const id = this.nextId++;
    const timeoutMs = options.timeoutMs ?? this.requestTimeoutMs;
    return new Promise<T>((resolve, reject) => {
      const entry: PendingRequest = {
        id,
        command,
        settled: false,
        resolve: (value: unknown) => resolve(value as T),
        reject,
      };
      if (timeoutMs > 0) {
        entry.timer = setTimeout(() => {
          const error = new VbeBridgeError(`VBE 桥命令超时（${command}，${timeoutMs} ms）。`, command);
          if (this.pending.has(id)) {
            this.settle(id, false, error);
          }
          // A blocked COM call also blocks the single-threaded worker. Stop it so the
          // next request can restart cleanly instead of timing out forever.
          if (this.child === child) {
            this.handleWorkerFailure(child, error, true);
          }
        }, timeoutMs);
        entry.timer.unref?.();
      }
      const signal = options.signal;
      if (signal) {
        const onAbort = (): void => {
          this.settle(id, false, createAbortError());
        };
        signal.addEventListener('abort', onAbort, { once: true });
        entry.removeAbortListener = () => signal.removeEventListener('abort', onAbort);
      }
      this.pending.set(id, entry);

      const line = `${JSON.stringify({ id, command, params: params ?? {} })}\n`;
      try {
        child.stdin.write(line, 'utf8', error => {
          if (error) {
            this.settle(id, false, new VbeBridgeError(`写入 VBE 桥失败：${error.message}`, command));
          }
        });
      } catch (error) {
        this.settle(id, false, new VbeBridgeError(`写入 VBE 桥失败：${errorMessage(error)}`, command));
      }
    });
  }

  async connect(options: VbeConnectOptions = {}): Promise<VbeConnectResult> {
    try {
      const raw = await this.request<Record<string, unknown>>('connect', {
        workbookPath: options.workbookPath,
        launchIfMissing: options.launchIfMissing,
      }, { timeoutMs: this.connectTimeoutMs });
      const connected = raw['connected'] !== false;
      const result: VbeConnectResult = {
        connected,
        hostApp: asString(raw['hostApp'], 'Excel'),
        hostVersion: asString(raw['hostVersion']),
        projects: normalizeProjects(raw['projects']),
      };
      if (raw['pid'] !== undefined && raw['pid'] !== null) {
        result.pid = asNumber(raw['pid']);
      }
      if (typeof raw['message'] === 'string' && raw['message']) {
        result.message = raw['message'];
      }
      this.connected = connected;
      if (connected) {
        this.emitter.fire({ type: 'connected', result });
      }
      return result;
    } catch (error) {
      this.emitter.fire({ type: 'error', message: errorMessage(error) });
      throw error;
    }
  }

  async disconnect(): Promise<void> {
    if (this.child && this.child.exitCode === null && !this.child.killed) {
      try {
        await this.request('disconnect', {}, { timeoutMs: 10_000 });
      } catch (error) {
        this.logger?.(`disconnect warning: ${errorMessage(error)}`);
      }
    }
    this.connected = false;
    this.emitter.fire({ type: 'disconnected' });
  }

  async listProjects(): Promise<VbeProjectInfo[]> {
    const raw = await this.request<unknown>('listProjects', {}, { timeoutMs: this.requestTimeoutMs });
    return normalizeProjects(raw);
  }

  async getComponentCode(project: string, component: string): Promise<VbeComponentCodeResult> {
    const raw = await this.request<unknown>('getComponentCode', { project, component });
    return normalizeComponentCodeResult(raw);
  }

  async setComponentCode(project: string, component: string, bodyCode: string): Promise<{ codeHash: string }> {
    const raw = await this.request<Record<string, unknown>>('setComponentCode', {
      project,
      component,
      code: bodyCode,
    });
    return { codeHash: asString(raw['codeHash']) };
  }

  async addComponent(project: string, kind: VbeComponentKind, name?: string): Promise<VbeComponentInfo> {
    const raw = await this.request<unknown>('addComponent', { project, kind, name });
    return normalizeComponentInfo(raw);
  }

  async removeComponent(project: string, component: string): Promise<void> {
    await this.request('removeComponent', { project, component });
  }

  async renameComponent(project: string, oldName: string, newName: string): Promise<void> {
    await this.request('renameComponent', { project, oldName, newName });
  }

  async runMacro(project: string, component: string, procedure: string, args?: unknown[]): Promise<VbeMacroResult> {
    const raw = await this.request<Record<string, unknown>>('runMacro', {
      project,
      component,
      procedure,
      args: args ?? [],
    }, { timeoutMs: this.macroTimeoutMs });
    const result: VbeMacroResult = { ok: asBoolean(raw['ok'], false) };
    if (raw['value'] !== undefined) { result.value = asString(raw['value']); }
    if (raw['valueType'] !== undefined) { result.valueType = asString(raw['valueType']); }
    if (raw['output'] !== undefined) { result.output = asString(raw['output']); }
    if (raw['errorNumber'] !== undefined) { result.errorNumber = asNumber(raw['errorNumber']); }
    if (raw['errorDescription'] !== undefined) { result.errorDescription = asString(raw['errorDescription']); }
    return result;
  }

  async evalImmediate(project: string, expression: string): Promise<VbeImmediateResult> {
    const raw = await this.request<Record<string, unknown>>('evalImmediate', {
      project,
      expression,
    }, { timeoutMs: this.evalTimeoutMs });
    const result: VbeImmediateResult = {
      ok: asBoolean(raw['ok'], false),
      output: asString(raw['output']),
    };
    if (raw['valueType'] !== undefined) { result.valueType = asString(raw['valueType']); }
    if (raw['errorNumber'] !== undefined) { result.errorNumber = asNumber(raw['errorNumber']); }
    if (raw['errorDescription'] !== undefined) { result.errorDescription = asString(raw['errorDescription']); }
    return result;
  }

  async getFormDesigner(project: string, component: string): Promise<VbeFormDesignerSnapshot> {
    const raw = await this.request<unknown>('getFormDesigner', { project, component });
    return normalizeFormDesignerSnapshot(raw);
  }

  async setFormControl(
    project: string,
    component: string,
    controlName: string,
    properties: Record<string, unknown>,
  ): Promise<VbeFormDesignerSnapshot> {
    const raw = await this.request<unknown>('setFormControl', {
      project,
      component,
      controlName,
      properties,
    });
    return normalizeFormDesignerSnapshot(raw);
  }

  async addFormControl(
    project: string,
    component: string,
    controlType: string,
    name: string,
    boundsPt: { left: number; top: number; width: number; height: number },
  ): Promise<VbeFormDesignerSnapshot> {
    const raw = await this.request<unknown>('addFormControl', {
      project,
      component,
      controlType,
      name,
      boundsPt,
    });
    return normalizeFormDesignerSnapshot(raw);
  }

  async removeFormControl(project: string, component: string, controlName: string): Promise<VbeFormDesignerSnapshot> {
    const raw = await this.request<unknown>('removeFormControl', { project, component, controlName });
    return normalizeFormDesignerSnapshot(raw);
  }

  async captureVbeWindow(target: 'designer' | 'main', project?: string, component?: string): Promise<VbeWindowCapture> {
    const raw = await this.request<unknown>('captureVbeWindow', { target, project, component });
    return normalizeWindowCapture(raw);
  }

  async focusVbeWindow(target: 'designer' | 'main' | 'code', project?: string, component?: string): Promise<void> {
    await this.request('focusVbeWindow', { target, project, component });
  }

  async dockVbeWindow(
    target: 'designer' | 'main',
    x: number,
    y: number,
    width: number,
    height: number,
    project?: string,
    component?: string,
  ): Promise<void> {
    await this.request('dockVbeWindow', { target, x, y, width, height, project, component });
  }

  async pollChanges(): Promise<{ changes: VbePollChange[]; projects: VbeProjectInfo[] }> {
    const raw = await this.request<Record<string, unknown>>('pollChanges', {}, { timeoutMs: this.pollTimeoutMs });
    const changes = asArray<unknown>(raw?.['changes'])
      .map(normalizePollChange)
      .filter((change): change is VbePollChange => Boolean(change));
    return {
      changes,
      projects: normalizeProjects(raw?.['projects']),
    };
  }

  dispose(): void {
    if (this.disposed) {
      return;
    }
    const child = this.child;
    const canDisconnect = this.connected
      && child !== undefined
      && child.exitCode === null
      && !child.killed;
    this.closing = true;
    this.disposed = true;
    this.connected = false;
    this.rejectAllPending(new VbeBridgeError('VBE 桥已关闭。'));

    let finished = false;
    const finish = (): void => {
      if (finished) {
        return;
      }
      finished = true;
      if (this.child === child) {
        this.child = undefined;
      }
      if (child) {
        try {
          child.stdin.end();
        } catch {
          // ignore
        }
        try {
          child.kill();
        } catch {
          // ignore
        }
      }
      this.emitter.dispose();
    };

    if (canDisconnect && child) {
      const id = this.nextId++;
      const entry: PendingRequest = {
        id,
        command: 'disconnect',
        settled: false,
        resolve: () => finish(),
        reject: () => finish(),
      };
      entry.timer = setTimeout(() => {
        if (this.pending.has(id)) {
          this.settle(id, false, new VbeBridgeError('VBE 桥关闭前断开连接超时。', 'disconnect'));
        }
      }, 1_000);
      entry.timer.unref?.();
      this.pending.set(id, entry);
      const line = `${JSON.stringify({ id, command: 'disconnect', params: {} })}\n`;
      try {
        child.stdin.write(line, 'utf8', error => {
          if (error) {
            this.settle(id, false, new VbeBridgeError(`写入 VBE 桥失败：${error.message}`, 'disconnect'));
          }
        });
      } catch (error) {
        this.settle(id, false, new VbeBridgeError(`写入 VBE 桥失败：${errorMessage(error)}`, 'disconnect'));
      }
      return;
    }
    finish();
  }

  private ensureWorker(): ChildProcessWithoutNullStreams {
    if (this.disposed) {
      throw new VbeBridgeError('VBE 桥已关闭。');
    }
    if (this.child && this.child.exitCode === null && !this.child.killed) {
      return this.child;
    }
    if (!existsSync(this.scriptPath)) {
      throw new VbeBridgeError(`找不到 VBE 桥脚本：${this.scriptPath}`);
    }
    let child: ChildProcessWithoutNullStreams;
    try {
      child = spawn(
        this.powershellPath,
        ['-STA', '-NoLogo', '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', this.scriptPath],
        {
          shell: false,
          windowsHide: true,
          stdio: ['pipe', 'pipe', 'pipe'],
          env: this.env ? { ...process.env, ...this.env } : process.env,
        },
      ) as ChildProcessWithoutNullStreams;
    } catch (error) {
      throw new VbeBridgeError(`无法启动 PowerShell VBE 桥：${errorMessage(error)}`);
    }
    this.child = child;
    this.stdoutBuffer = '';
    this.stderrTail = '';

    child.stdout.setEncoding('utf8');
    child.stdout.on('data', (chunk: string) => {
      if (this.child !== child) {
        return;
      }
      this.stdoutBuffer += chunk;
      let newlineIndex = this.stdoutBuffer.indexOf('\n');
      while (newlineIndex >= 0) {
        const line = this.stdoutBuffer.slice(0, newlineIndex).replace(/\r$/, '');
        this.stdoutBuffer = this.stdoutBuffer.slice(newlineIndex + 1);
        if (line.trim()) {
          this.handleStdoutLine(line);
        }
        newlineIndex = this.stdoutBuffer.indexOf('\n');
      }
    });
    child.stderr.setEncoding('utf8');
    child.stderr.on('data', (chunk: string) => {
      this.stderrTail = (this.stderrTail + chunk).slice(-8_192);
      this.logger?.(chunk);
    });
    child.stdin.on('error', error => {
      this.logger?.(`stdin error: ${error.message}`);
    });
    child.on('error', error => {
      if (this.child === child) {
        this.handleWorkerFailure(child, new VbeBridgeError(`PowerShell VBE 桥启动失败：${error.message}`), true);
      }
    });
    child.on('exit', (code, signal) => {
      if (this.child === child) {
        const tail = this.stderrTail.trim();
        const detail = tail ? `：${tail.slice(-2_000)}` : '';
        this.handleWorkerFailure(
          child,
          new VbeBridgeError(`PowerShell VBE 桥已退出（code=${code ?? 'null'}${signal ? `, signal=${signal}` : ''}）${detail}`),
          true,
        );
      }
    });
    return child;
  }

  private handleStdoutLine(line: string): void {
    let response: Record<string, unknown>;
    try {
      response = JSON.parse(line) as Record<string, unknown>;
    } catch {
      this.logger?.(`Ignoring non-JSON bridge output: ${line.slice(0, 500)}`);
      return;
    }
    const id = asNumber(response['id'], Number.NaN);
    if (!Number.isFinite(id)) {
      this.logger?.(`Ignoring bridge output without id: ${line.slice(0, 500)}`);
      return;
    }
    const entry = this.pending.get(id);
    if (!entry) {
      // Response for a request that already timed out or was cancelled.
      return;
    }
    if (response['ok'] === true) {
      this.settle(id, true, response['result']);
      return;
    }
    const rawError = (response['error'] ?? {}) as Record<string, unknown>;
    const message = asString(rawError['message'], `VBE 桥命令失败：${entry.command}`);
    const remoteType = typeof rawError['type'] === 'string' ? rawError['type'] : undefined;
    this.settle(id, false, new VbeBridgeError(message, entry.command, remoteType));
  }

  private settle(id: number, ok: boolean, payload: unknown): void {
    const entry = this.pending.get(id);
    if (!entry || entry.settled) {
      return;
    }
    this.pending.delete(id);
    entry.settled = true;
    if (entry.timer) {
      clearTimeout(entry.timer);
      entry.timer = undefined;
    }
    entry.removeAbortListener?.();
    if (ok) {
      entry.resolve(payload);
    } else {
      entry.reject(payload);
    }
  }

  private rejectAllPending(error: Error): void {
    for (const id of [...this.pending.keys()]) {
      this.settle(id, false, error);
    }
  }

  private handleWorkerFailure(child: ChildProcessWithoutNullStreams, error: Error, kill = false): void {
    if (this.child !== child) {
      return;
    }
    this.child = undefined;
    this.stdoutBuffer = '';
    this.connected = false;
    this.rejectAllPending(error);
    if (kill) {
      try {
        child.kill();
      } catch {
        // ignore
      }
    }
    if (!this.closing && !this.disposed) {
      this.emitter.fire({ type: 'error', message: error.message });
    }
  }
}

/* -------------------------------------------------------------------------- */
/* VbeManager                                                                 */
/* -------------------------------------------------------------------------- */

export interface VbeManagerOptions {
  /** Poll interval in milliseconds. Default 1500 ms. */
  pollIntervalMs?: number;
  /** Whether connect() automatically starts polling. Default true. */
  autoPoll?: boolean;
  /** Options used when no custom transport is injected. */
  transportOptions?: PowerShellTransportOptions;
}

export interface VbeConnectionInfo {
  status: VbeConnectionStatus;
  connected: boolean;
  hostApp?: string;
  hostVersion?: string;
  pid?: number;
  message?: string;
  projects: VbeProjectInfo[];
}

export interface VbeChangesPayload {
  changes: VbePollChange[];
  projects: VbeProjectInfo[];
}

export interface VbeComponentRenameEvent {
  project: string;
  oldName: string;
  newName: string;
}

export class VbeManager {
  readonly transport: VbeBridgeTransport;
  private readonly pollIntervalMs: number;
  private readonly autoPoll: boolean;

  private readonly stateEmitter = new SimpleEventEmitter<VbeConnectionStatus>();
  private readonly projectsEmitter = new SimpleEventEmitter<VbeProjectInfo[]>();
  private readonly changesEmitter = new SimpleEventEmitter<VbeChangesPayload>();
  private readonly renameEmitter = new SimpleEventEmitter<VbeComponentRenameEvent>();

  readonly onDidChangeState = this.stateEmitter.event;
  readonly onDidChangeProjects = this.projectsEmitter.event;
  readonly onDidReceiveChanges = this.changesEmitter.event;
  readonly onDidRenameComponent = this.renameEmitter.event;

  private currentStatus: VbeConnectionStatus = 'disconnected';
  private cachedProjects: VbeProjectInfo[] = [];
  private hostAppValue: string | undefined;
  private hostVersionValue: string | undefined;
  private pidValue: number | undefined;
  private lastErrorValue: string | undefined;
  private messageValue: string | undefined;

  private pollTimer: ReturnType<typeof setInterval> | undefined;
  private polling = false;
  private disposed = false;
  private readonly transportSubscription: DisposableLike;

  constructor(transport?: VbeBridgeTransport, options: VbeManagerOptions = {}) {
    this.transport = transport ?? new PowerShellVbeTransport(options.transportOptions);
    this.pollIntervalMs = options.pollIntervalMs ?? DEFAULT_POLL_INTERVAL_MS;
    this.autoPoll = options.autoPoll ?? true;
    this.transportSubscription = this.transport.onEvent(event => this.handleTransportEvent(event));
  }

  get status(): VbeConnectionStatus {
    return this.currentStatus;
  }

  get connected(): boolean {
    return this.currentStatus === 'connected';
  }

  get projects(): VbeProjectInfo[] {
    return this.cachedProjects;
  }

  get hostApp(): string | undefined {
    return this.hostAppValue;
  }

  get hostVersion(): string | undefined {
    return this.hostVersionValue;
  }

  get pid(): number | undefined {
    return this.pidValue;
  }

  get lastError(): string | undefined {
    return this.lastErrorValue;
  }

  getConnectionInfo(): VbeConnectionInfo {
    const info: VbeConnectionInfo = {
      status: this.currentStatus,
      connected: this.connected,
      projects: [...this.cachedProjects],
    };
    if (this.hostAppValue !== undefined) { info.hostApp = this.hostAppValue; }
    if (this.hostVersionValue !== undefined) { info.hostVersion = this.hostVersionValue; }
    if (this.pidValue !== undefined) { info.pid = this.pidValue; }
    if (this.messageValue !== undefined) { info.message = this.messageValue; }
    return info;
  }

  async connect(options: VbeConnectOptions = {}): Promise<VbeConnectResult> {
    this.assertAlive();
    this.lastErrorValue = undefined;
    this.setStatus('connecting');
    try {
      const result = await this.transport.connect(options);
      this.applyConnectResult(result);
      if (!result.connected) {
        this.lastErrorValue = result.message ?? 'VBE 连接未建立。';
        this.stopPolling();
        this.setStatus('error');
      } else if (this.autoPoll) {
        this.startPolling();
      }
      return result;
    } catch (error) {
      this.lastErrorValue = errorMessage(error);
      this.stopPolling();
      this.setStatus('error');
      throw error;
    }
  }

  async disconnect(): Promise<void> {
    if (this.disposed) {
      return;
    }
    this.stopPolling();
    try {
      await this.transport.disconnect();
    } catch (error) {
      this.lastErrorValue = errorMessage(error);
    } finally {
      this.hostAppValue = undefined;
      this.hostVersionValue = undefined;
      this.pidValue = undefined;
      this.setProjects([], false);
      this.setStatus('disconnected');
    }
  }

  async listProjects(): Promise<VbeProjectInfo[]> {
    this.assertAlive();
    const projects = normalizeProjects(await this.transport.listProjects());
    this.setProjects(projects, false);
    return projects;
  }

  async refreshProjects(): Promise<VbeProjectInfo[]> {
    this.assertConnected();
    return this.listProjects();
  }

  async pollOnce(): Promise<VbeChangesPayload> {
    this.assertAlive();
    const raw = await this.transport.pollChanges();
    const changes = Array.isArray(raw.changes) ? raw.changes : [];
    const projects = normalizeProjects(raw.projects ?? this.cachedProjects);
    this.setProjects(projects, false);
    const payload: VbeChangesPayload = { changes, projects: this.cachedProjects };
    if (changes.length > 0) {
      this.changesEmitter.fire(payload);
    }
    return payload;
  }

  startPolling(intervalMs = this.pollIntervalMs): void {
    if (this.disposed || this.pollTimer) {
      return;
    }
    const delay = Math.max(25, intervalMs);
    this.pollTimer = setInterval(() => {
      void this.pollTick();
    }, delay);
    this.pollTimer.unref?.();
  }

  stopPolling(): void {
    if (this.pollTimer) {
      clearInterval(this.pollTimer);
      this.pollTimer = undefined;
    }
  }

  async getComponentCode(project: string, component: string): Promise<VbeComponentCodeResult> {
    this.assertConnected();
    return normalizeComponentCodeResult(await this.transport.getComponentCode(project, component));
  }

  async setComponentCode(project: string, component: string, bodyCode: string): Promise<{ codeHash: string }> {
    this.assertConnected();
    const result = await this.transport.setComponentCode(project, component, bodyCode);
    this.updateCachedComponent(project, component, info => {
      info.codeHash = result.codeHash;
    });
    return result;
  }

  async addComponent(project: string, kind: VbeComponentKind, name?: string): Promise<VbeComponentInfo> {
    this.assertConnected();
    const raw = await this.transport.addComponent(project, kind, name);
    const info = normalizeComponentInfo(raw);
    const projects = this.cachedProjects.map(item => {
      if (item.name.toLowerCase() !== project.toLowerCase()) {
        return item;
      }
      const components = item.components.filter(existing => existing.name.toLowerCase() !== info.name.toLowerCase());
      components.push(info);
      return { ...item, components };
    });
    this.setProjects(projects, true);
    return info;
  }

  async removeComponent(project: string, component: string): Promise<void> {
    this.assertConnected();
    await this.transport.removeComponent(project, component);
    const projects = this.cachedProjects.map(item => {
      if (item.name.toLowerCase() !== project.toLowerCase()) {
        return item;
      }
      return {
        ...item,
        components: item.components.filter(existing => existing.name.toLowerCase() !== component.toLowerCase()),
      };
    });
    this.setProjects(projects, true);
  }

  async renameComponent(project: string, oldName: string, newName: string): Promise<void> {
    this.assertConnected();
    await this.transport.renameComponent(project, oldName, newName);
    let actualProjectName = project;
    const projects = this.cachedProjects.map(item => {
      if (item.name.toLowerCase() !== project.toLowerCase()) {
        return item;
      }
      actualProjectName = item.name;
      return {
        ...item,
        components: item.components.map(existing =>
          existing.name.toLowerCase() === oldName.toLowerCase() ? { ...existing, name: newName } : existing),
      };
    });
    this.setProjects(projects, true);
    this.renameEmitter.fire({ project: actualProjectName, oldName, newName });
  }

  async runMacro(project: string, component: string, procedure: string, args?: unknown[]): Promise<VbeMacroResult> {
    this.assertConnected();
    return this.transport.runMacro(project, component, procedure, args);
  }

  async evalImmediate(project: string, expression: string): Promise<VbeImmediateResult> {
    this.assertConnected();
    return this.transport.evalImmediate(project, expression);
  }

  async getFormDesigner(project: string, component: string): Promise<VbeFormDesignerSnapshot> {
    this.assertConnected();
    return normalizeFormDesignerSnapshot(await this.transport.getFormDesigner(project, component));
  }

  async setFormControl(
    project: string,
    component: string,
    controlName: string,
    properties: Record<string, unknown>,
  ): Promise<VbeFormDesignerSnapshot> {
    this.assertConnected();
    const snapshot = normalizeFormDesignerSnapshot(
      await this.transport.setFormControl(project, component, controlName, properties),
    );
    this.updateCachedComponent(project, component, info => {
      info.designerHash = snapshot.designerHash;
    });
    return snapshot;
  }

  async addFormControl(
    project: string,
    component: string,
    controlType: string,
    name: string,
    boundsPt: { left: number; top: number; width: number; height: number },
  ): Promise<VbeFormDesignerSnapshot> {
    this.assertConnected();
    const snapshot = normalizeFormDesignerSnapshot(
      await this.transport.addFormControl(project, component, controlType, name, boundsPt),
    );
    this.updateCachedComponent(project, component, info => {
      info.designerHash = snapshot.designerHash;
    });
    return snapshot;
  }

  async removeFormControl(project: string, component: string, controlName: string): Promise<VbeFormDesignerSnapshot> {
    this.assertConnected();
    const snapshot = normalizeFormDesignerSnapshot(
      await this.transport.removeFormControl(project, component, controlName),
    );
    this.updateCachedComponent(project, component, info => {
      info.designerHash = snapshot.designerHash;
    });
    return snapshot;
  }

  async captureVbeWindow(target: 'designer' | 'main', project?: string, component?: string): Promise<VbeWindowCapture> {
    this.assertConnected();
    return normalizeWindowCapture(await this.transport.captureVbeWindow(target, project, component));
  }

  async focusVbeWindow(target: 'designer' | 'main' | 'code', project?: string, component?: string): Promise<void> {
    this.assertConnected();
    await this.transport.focusVbeWindow(target, project, component);
  }

  async dockVbeWindow(
    target: 'designer' | 'main',
    x: number,
    y: number,
    width: number,
    height: number,
    project?: string,
    component?: string,
  ): Promise<void> {
    this.assertConnected();
    await this.transport.dockVbeWindow(target, x, y, width, height, project, component);
  }

  dispose(): void {
    if (this.disposed) {
      return;
    }
    this.disposed = true;
    this.stopPolling();
    this.transportSubscription.dispose();
    try {
      this.transport.dispose();
    } catch {
      // ignore
    }
    this.stateEmitter.dispose();
    this.projectsEmitter.dispose();
    this.changesEmitter.dispose();
    this.renameEmitter.dispose();
  }

  private assertAlive(): void {
    if (this.disposed) {
      throw new Error('VBE 管理器已关闭。');
    }
  }

  private assertConnected(): void {
    this.assertAlive();
    if (!this.connected) {
      throw new Error('VBE 尚未连接，请先连接 Excel。');
    }
  }

  private async pollTick(): Promise<void> {
    if (this.disposed || this.polling || this.currentStatus !== 'connected') {
      return;
    }
    this.polling = true;
    try {
      await this.pollOnce();
    } catch (error) {
      this.lastErrorValue = errorMessage(error);
      this.stopPolling();
      if (this.currentStatus === 'connected') {
        this.setStatus('error');
      }
    } finally {
      this.polling = false;
    }
  }

  private applyConnectResult(result: VbeConnectResult): void {
    if (result.connected) {
      this.hostAppValue = result.hostApp;
      this.hostVersionValue = result.hostVersion;
      this.pidValue = result.pid;
      this.messageValue = result.message;
      this.lastErrorValue = undefined;
      this.setProjects(result.projects ?? [], false);
      this.setStatus('connected');
    } else {
      this.messageValue = result.message;
      this.setStatus('error');
    }
  }

  private handleTransportEvent(event: VbeBridgeEvent): void {
    if (this.disposed) {
      return;
    }
    if (event.type === 'connected') {
      this.applyConnectResult(event.result);
      if (event.result.connected && this.autoPoll) {
        this.startPolling();
      }
      return;
    }
    if (event.type === 'disconnected') {
      this.stopPolling();
      this.hostAppValue = undefined;
      this.hostVersionValue = undefined;
      this.pidValue = undefined;
      if (event.reason) {
        this.messageValue = event.reason;
      }
      this.setProjects([], false);
      this.setStatus('disconnected');
      return;
    }
    if (event.type === 'changes') {
      const projects = normalizeProjects(event.projects ?? this.cachedProjects);
      this.setProjects(projects, false);
      if (event.changes && event.changes.length > 0) {
        this.changesEmitter.fire({ changes: event.changes, projects: this.cachedProjects });
      }
      return;
    }
    if (event.type === 'error') {
      this.lastErrorValue = event.message;
      this.stopPolling();
      this.setStatus('error');
    }
  }

  private setStatus(status: VbeConnectionStatus): void {
    if (this.currentStatus === status) {
      return;
    }
    this.currentStatus = status;
    this.stateEmitter.fire(status);
  }

  private setProjects(projects: VbeProjectInfo[], force: boolean): void {
    const next = [...projects];
    if (!force) {
      let same = next.length === this.cachedProjects.length;
      if (same) {
        try {
          same = JSON.stringify(next) === JSON.stringify(this.cachedProjects);
        } catch {
          same = false;
        }
      }
      if (same) {
        return;
      }
    }
    this.cachedProjects = next;
    this.projectsEmitter.fire(this.cachedProjects);
  }

  private updateCachedComponent(
    project: string,
    component: string,
    update: (info: VbeComponentInfo) => void,
  ): void {
    let changed = false;
    const projects = this.cachedProjects.map(item => {
      if (item.name.toLowerCase() !== project.toLowerCase()) {
        return item;
      }
      const components = item.components.map(existing => {
        if (existing.name.toLowerCase() !== component.toLowerCase()) {
          return existing;
        }
        const clone: VbeComponentInfo = { ...existing };
        update(clone);
        changed = true;
        return clone;
      });
      return changed ? { ...item, components } : item;
    });
    if (changed) {
      this.setProjects(projects, true);
    }
  }
}

/* -------------------------------------------------------------------------- */
/* VbeFileSystemProvider (scheme: "vbe")                                      */
/* -------------------------------------------------------------------------- */

export interface VbeUriLocation {
  kind: 'root' | 'project' | 'file';
  project?: string;
  component?: string;
  extension?: string;
}

const FILE_TYPE_FILE = 1;
const FILE_TYPE_DIRECTORY = 2;
const CHANGE_CREATED = 1;
const CHANGE_CHANGED = 2;
const CHANGE_DELETED = 3;

type VscodeModule = typeof import('vscode');
let cachedVscode: VscodeModule | undefined | null = null;

function tryGetVscode(): VscodeModule | undefined {
  if (cachedVscode !== null) {
    return cachedVscode ?? undefined;
  }
  try {
    // Lazy require keeps this module usable under plain node:test unit tests.
    cachedVscode = require('vscode') as VscodeModule;
  } catch {
    cachedVscode = undefined;
  }
  return cachedVscode ?? undefined;
}

function uriFromString(text: string): vscode.Uri {
  const vs = tryGetVscode();
  if (vs?.Uri?.parse) {
    try {
      return vs.Uri.parse(text);
    } catch {
      // fall through to the lightweight shim
    }
  }
  let rawPath = text;
  try {
    rawPath = new URL(text).pathname;
  } catch {
    // keep raw text
  }
  const decodedPath = (() => {
    try {
      return decodeURIComponent(rawPath);
    } catch {
      return rawPath;
    }
  })();
  return {
    scheme: 'vbe',
    authority: '',
    path: decodedPath,
    query: '',
    fragment: '',
    fsPath: text,
    with: () => uriFromString(text),
    toJSON: () => ({ scheme: 'vbe', path: decodedPath, fsPath: text, external: text }),
    toString: () => text,
  } as unknown as vscode.Uri;
}

function fileSystemError(code: string, uriText: string, message: string): Error {
  const vs = tryGetVscode();
  const factory = vs?.FileSystemError
    ? (vs.FileSystemError as unknown as Record<string, ((uri: vscode.Uri, msg?: string) => Error) | undefined>)[code]
    : undefined;
  if (typeof factory === 'function') {
    try {
      return factory(uriFromString(uriText), message);
    } catch {
      // fall through to plain error
    }
  }
  const error = new Error(message) as Error & { code?: string };
  error.name = 'FileSystemError';
  error.code = code;
  return error;
}

export function parseVbeLocation(uriText: string): VbeUriLocation {
  let parsed: URL;
  try {
    parsed = new URL(uriText);
  } catch {
    throw new Error(`无效的 VBE URI：${uriText}`);
  }
  if (parsed.protocol !== 'vbe:') {
    throw new Error(`不支持的 URI 协议（需要 vbe:）：${uriText}`);
  }
  const segments = parsed.pathname
    .split('/')
    .filter(segment => segment.length > 0)
    .map(segment => {
      try {
        return decodeURIComponent(segment);
      } catch {
        return segment;
      }
    });
  if (segments.length === 0) {
    return { kind: 'root' };
  }
  if (segments.length === 1) {
    return { kind: 'project', project: segments[0]! };
  }
  const project = segments[0]!;
  const fileName = segments.slice(1).join('/');
  const match = /^(.+?)(\.(?:bas|cls|frm))$/i.exec(fileName);
  // Greedy base keeps dots inside component names (e.g. "My.Module.bas").
  const greedy = /^(.+)(\.(?:bas|cls|frm))$/i.exec(fileName);
  const resolved = greedy ?? match;
  if (!resolved) {
    return { kind: 'file', project, component: fileName, extension: '' };
  }
  return {
    kind: 'file',
    project,
    component: resolved[1]!,
    extension: resolved[2]!.toLowerCase(),
  };
}

interface ResolvedComponent {
  project: VbeProjectInfo;
  component: VbeComponentInfo;
  key: string;
  uriText: string;
}

export class VbeFileSystemProvider implements vscode.FileSystemProvider {
  static readonly scheme = 'vbe';

  private readonly changeEmitter = new SimpleEventEmitter<vscode.FileChangeEvent[]>();
  readonly onDidChangeFile = this.changeEmitter.event;

  private readonly stats = new Map<string, { mtime: number; size: number }>();
  private readonly changesSubscription: DisposableLike;

  constructor(private readonly manager: VbeManager) {
    this.changesSubscription = manager.onDidReceiveChanges(payload => {
      this.handleManagerChanges(payload.changes);
    });
  }

  watch(_uri: vscode.Uri, _options: { recursive: boolean; excludes: string[] }): DisposableLike {
    // Changes are driven by VbeManager polling; no per-URI watcher is needed.
    return { dispose: () => undefined };
  }

  async stat(uri: vscode.Uri): Promise<vscode.FileStat> {
    const uriText = uri.toString();
    const location = parseVbeLocation(uriText);
    if (location.kind === 'root') {
      return { type: FILE_TYPE_DIRECTORY as vscode.FileType, ctime: 0, mtime: 0, size: 0 };
    }
    if (location.kind === 'project') {
      const project = await this.findProject(location.project!, true);
      if (!project) {
        throw fileSystemError('FileNotFound', uriText, `找不到 VBE 工程：${location.project}`);
      }
      return { type: FILE_TYPE_DIRECTORY as vscode.FileType, ctime: 0, mtime: 0, size: 0 };
    }
    const resolved = await this.resolveFile(uriText, location, false);
    const cached = this.stats.get(resolved.key);
    if (cached) {
      return { type: FILE_TYPE_FILE as vscode.FileType, ctime: cached.mtime, mtime: cached.mtime, size: cached.size };
    }
    try {
      const codeResult = await this.manager.getComponentCode(resolved.project.name, resolved.component.name);
      const size = new TextEncoder().encode(codeResult.code).byteLength;
      this.stats.set(resolved.key, { mtime: Date.now(), size });
      const stat = this.stats.get(resolved.key)!;
      return { type: FILE_TYPE_FILE as vscode.FileType, ctime: stat.mtime, mtime: stat.mtime, size: stat.size };
    } catch (error) {
      throw fileSystemError('Unavailable', uriText, `无法读取 VBE 组件：${errorMessage(error)}`);
    }
  }

  async readFile(uri: vscode.Uri): Promise<Uint8Array> {
    const uriText = uri.toString();
    const location = parseVbeLocation(uriText);
    if (location.kind !== 'file') {
      throw fileSystemError('FileIsADirectory', uriText, 'VBE 目录不是文件。');
    }
    const resolved = await this.resolveFile(uriText, location, false);
    try {
      const result = await this.manager.getComponentCode(resolved.project.name, resolved.component.name);
      const bytes = new TextEncoder().encode(result.code);
      this.stats.set(resolved.key, { mtime: Date.now(), size: bytes.byteLength });
      return bytes;
    } catch (error) {
      throw fileSystemError('Unavailable', uriText, `无法读取 VBE 组件：${errorMessage(error)}`);
    }
  }

  async writeFile(
    uri: vscode.Uri,
    content: Uint8Array,
    _options: { create: boolean; overwrite: boolean },
  ): Promise<void> {
    const uriText = uri.toString();
    const location = parseVbeLocation(uriText);
    if (location.kind !== 'file') {
      throw fileSystemError('FileIsADirectory', uriText, '不能向 VBE 目录写入内容。');
    }
    const resolved = await this.resolveFile(uriText, location, true);
    const text = new TextDecoder('utf-8').decode(content);
    try {
      await this.manager.setComponentCode(resolved.project.name, resolved.component.name, text);
    } catch (error) {
      throw fileSystemError('Unavailable', uriText, `无法写入 VBE 组件：${errorMessage(error)}`);
    }
    // Size is recomputed lazily from the stored VBE code; invalidate cache entry.
    this.stats.delete(resolved.key);
    this.changeEmitter.fire([{ type: CHANGE_CHANGED as vscode.FileChangeType, uri: uriFromString(uriText) }]);
  }

  async readDirectory(uri: vscode.Uri): Promise<[string, vscode.FileType][]> {
    const uriText = uri.toString();
    const location = parseVbeLocation(uriText);
    if (location.kind === 'root') {
      const projects = await this.listProjectsOrThrow(uriText);
      return projects.map(project => [project.name, FILE_TYPE_DIRECTORY as vscode.FileType]);
    }
    if (location.kind === 'project') {
      const project = await this.findProject(location.project!, true);
      if (!project) {
        throw fileSystemError('FileNotFound', uriText, `找不到 VBE 工程：${location.project}`);
      }
      return project.components.map(component => [
        `${component.name}${kindToExtension(component.kind)}`,
        FILE_TYPE_FILE as vscode.FileType,
      ]);
    }
    throw fileSystemError('FileNotADirectory', uriText, 'VBE 组件不是目录。');
  }

  async createDirectory(_uri: vscode.Uri): Promise<void> {
    // VBE project/component directories are implicit; creating them is a no-op.
  }

  async delete(uri: vscode.Uri, _options: { recursive: boolean }): Promise<void> {
    const uriText = uri.toString();
    const location = parseVbeLocation(uriText);
    if (location.kind !== 'file') {
      throw fileSystemError('NoPermissions', uriText, '不能删除 VBE 工程目录。');
    }
    const resolved = await this.resolveFile(uriText, location, false);
    try {
      await this.manager.removeComponent(resolved.project.name, resolved.component.name);
    } catch (error) {
      throw fileSystemError('Unavailable', uriText, `无法删除 VBE 组件：${errorMessage(error)}`);
    }
    this.stats.delete(resolved.key);
    this.changeEmitter.fire([{ type: CHANGE_DELETED as vscode.FileChangeType, uri: uriFromString(uriText) }]);
  }

  async rename(oldUri: vscode.Uri, newUri: vscode.Uri, _options: { overwrite: boolean }): Promise<void> {
    const oldText = oldUri.toString();
    const newText = newUri.toString();
    const oldLocation = parseVbeLocation(oldText);
    const newLocation = parseVbeLocation(newText);
    if (oldLocation.kind !== 'file' || newLocation.kind !== 'file') {
      throw fileSystemError('NoPermissions', oldText, '只能重命名 VBE 组件文件。');
    }
    const resolved = await this.resolveFile(oldText, oldLocation, false);
    const targetProject = await this.findProject(newLocation.project!, true);
    if (!targetProject) {
      throw fileSystemError('FileNotFound', newText, `找不到 VBE 工程：${newLocation.project}`);
    }
    if (targetProject.name.toLowerCase() !== resolved.project.name.toLowerCase()) {
      throw fileSystemError('NoPermissions', newText, '不支持跨 VBE 工程重命名组件。');
    }
    const newComponentName = newLocation.component ?? '';
    if (!newComponentName) {
      throw fileSystemError('FileNotFound', newText, '重命名目标缺少组件名。');
    }
    const expectedExtension = kindToExtension(resolved.component.kind);
    if ((newLocation.extension ?? '').toLowerCase() !== expectedExtension) {
      throw fileSystemError(
        'NoPermissions',
        newText,
        `重命名不能改变 VBE 组件类型（需要 ${expectedExtension} 扩展名）。`,
      );
    }
    try {
      await this.manager.renameComponent(resolved.project.name, resolved.component.name, newComponentName);
    } catch (error) {
      throw fileSystemError('Unavailable', oldText, `无法重命名 VBE 组件：${errorMessage(error)}`);
    }
    this.stats.delete(resolved.key);
    const newKey = buildVbeUri(targetProject.name, newComponentName, resolved.component.kind);
    this.stats.delete(newKey);
    this.changeEmitter.fire([
      { type: CHANGE_DELETED as vscode.FileChangeType, uri: uriFromString(oldText) },
      { type: CHANGE_CREATED as vscode.FileChangeType, uri: uriFromString(newText) },
    ]);
  }

  dispose(): void {
    this.changesSubscription.dispose();
    this.changeEmitter.dispose();
    this.stats.clear();
  }

  private async listProjectsOrThrow(uriText: string): Promise<VbeProjectInfo[]> {
    if (!this.manager.connected) {
      const cached = this.manager.projects;
      if (cached.length > 0) {
        return cached;
      }
      throw fileSystemError('Unavailable', uriText, 'VBE 尚未连接，无法列出工程。');
    }
    if (this.manager.projects.length > 0) {
      return this.manager.projects;
    }
    try {
      return await this.manager.refreshProjects();
    } catch (error) {
      throw fileSystemError('Unavailable', uriText, `无法列出 VBE 工程：${errorMessage(error)}`);
    }
  }

  private async findProject(projectName: string, refreshIfMissing: boolean): Promise<VbeProjectInfo | undefined> {
    const lookup = (): VbeProjectInfo | undefined =>
      this.manager.projects.find(project => project.name.toLowerCase() === projectName.toLowerCase());
    let project = lookup();
    if (!project && refreshIfMissing && this.manager.connected) {
      try {
        await this.manager.refreshProjects();
      } catch {
        // keep undefined; caller reports FileNotFound/Unavailable
      }
      project = lookup();
    }
    return project;
  }

  private async resolveFile(
    uriText: string,
    location: VbeUriLocation,
    createComponent: boolean,
  ): Promise<ResolvedComponent> {
    if (location.kind !== 'file') {
      throw fileSystemError('FileIsADirectory', uriText, 'VBE 目录不是组件文件。');
    }
    if (!this.manager.connected) {
      // Allow cached lookups while reconnecting? Writes/reads need a live connection.
      throw fileSystemError('Unavailable', uriText, 'VBE 尚未连接，请先连接 Excel。');
    }
    const projectName = location.project ?? '';
    const componentName = location.component ?? '';
    if (!projectName || !componentName) {
      throw fileSystemError('FileNotFound', uriText, `无效的 VBE 组件路径：${uriText}`);
    }
    const project = await this.findProject(projectName, true);
    if (!project) {
      throw fileSystemError('FileNotFound', uriText, `找不到 VBE 工程：${projectName}`);
    }
    let component = project.components.find(item => item.name.toLowerCase() === componentName.toLowerCase());
    if (!component) {
      if (!createComponent) {
        throw fileSystemError('FileNotFound', uriText, `找不到 VBE 组件：${project.name}.${componentName}`);
      }
      const kind = kindFromExtension(location.extension ?? '');
      if (!kind) {
        throw fileSystemError('FileNotFound', uriText, `无法从扩展名推断 VBE 组件类型：${uriText}`);
      }
      try {
        component = await this.manager.addComponent(project.name, kind, componentName);
      } catch (error) {
        throw fileSystemError('Unavailable', uriText, `无法创建 VBE 组件：${errorMessage(error)}`);
      }
    } else {
      const expectedExtension = kindToExtension(component.kind);
      if ((location.extension ?? '').toLowerCase() !== expectedExtension) {
        throw fileSystemError(
          'FileNotFound',
          uriText,
          `VBE 组件 ${project.name}.${component.name} 的扩展名应为 ${expectedExtension}。`,
        );
      }
    }
    const key = buildVbeUri(project.name, component.name, component.kind);
    return { project, component, key, uriText };
  }

  private handleManagerChanges(changes: VbePollChange[]): void {
    const events: vscode.FileChangeEvent[] = [];
    for (const change of changes) {
      const component = change.component;
      if (!component) {
        continue;
      }
      let kind = change.componentKind;
      if (!kind) {
        const project = this.manager.projects.find(item => item.name.toLowerCase() === change.project.toLowerCase());
        kind = project?.components.find(item => item.name.toLowerCase() === component.toLowerCase())?.kind;
      }
      if (!kind) {
        continue;
      }
      const uriText = buildVbeUri(change.project, component, kind);
      if (change.kind === 'codeChanged') {
        this.stats.delete(uriText);
        events.push({ type: CHANGE_CHANGED as vscode.FileChangeType, uri: uriFromString(uriText) });
      } else if (change.kind === 'componentAdded') {
        this.stats.delete(uriText);
        events.push({ type: CHANGE_CREATED as vscode.FileChangeType, uri: uriFromString(uriText) });
      } else if (change.kind === 'componentRemoved') {
        this.stats.delete(uriText);
        events.push({ type: CHANGE_DELETED as vscode.FileChangeType, uri: uriFromString(uriText) });
      }
    }
    if (events.length > 0) {
      this.changeEmitter.fire(events);
    }
  }
}

function kindFromExtension(extension: string): VbeComponentKind | undefined {
  const normalized = extension.toLowerCase();
  if (normalized === '.bas') { return 'standard'; }
  if (normalized === '.cls') { return 'class'; }
  if (normalized === '.frm') { return 'form'; }
  return undefined;
}
