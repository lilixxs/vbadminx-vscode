import { randomUUID } from 'node:crypto';
import * as vscode from 'vscode';
import { t } from './i18n';
import { parseFormDesign, parseNumericProperty, type FormDesign } from './formDesign';
import { inferFormDesignFromCode } from './formInfer';
import { buildDesignerPayload, buildRenderPayload, renderInteractiveFormPage } from './formHtml';
import {
  addControlToFrmText,
  ensureEventHandlerInFrmText,
  removeControlFromFrmText,
  updateControlInFrmText,
  vbeSnapshotToFormDesign,
  type ControlBoundsTwips,
  type FormPropertyValue,
} from './formDesigner';
import {
  parseVbeUri,
  twipsToPoints,
  type VbeBridgeTransport,
  type VbeConnectOptions,
  type VbeFormDesignerSnapshot,
  type VbeWindowCapture,
} from './vbe/types';

/**
 * 窗体预览 / 交互式设计器：在侧边打开 WebView。
 * - 只读预览不执行 VBA，不读取 .frx 二进制资源；文档变化后 250 ms 内热更新。
 * - 设计器模式编辑 .frm 设计段；可选通过 VBE 依赖同步到实时 VBE 设计器。
 * - VBE 原生界面模式轮询/触发 captureVbeWindow 并把 PNG 帧推送给 WebView。
 */
const MAX_BYTES = 2 * 1024 * 1024;
const DEBOUNCE_MS = 250;
const VBE_CAPTURE_INTERVAL_MS = 800;

const ALLOWED_PROPERTIES = new Set([
  'caption', 'text', 'left', 'top', 'width', 'height', 'clientwidth', 'clientheight',
  'backcolor', 'forecolor', 'visible', 'enabled', 'tabindex', 'value',
]);

/** 可选的 VBE 桥接能力；结构兼容 VbeBridgeTransport（仅依赖用到的方法）。 */
export interface FormVbeDeps {
  /** 也可传入完整传输层，其余能力优先使用本对象上的回调。 */
  transport?: VbeBridgeTransport;
  isConnected?: () => boolean;
  isVbeConnected?: () => boolean;
  connect?: (options?: VbeConnectOptions) => Promise<unknown>;
  getFormDesigner?: (project: string, component: string) => Promise<VbeFormDesignerSnapshot>;
  setFormControl?: (
    project: string,
    component: string,
    controlName: string | '__FORM__',
    properties: Record<string, unknown>,
  ) => Promise<VbeFormDesignerSnapshot>;
  addFormControl?: (
    project: string,
    component: string,
    controlType: string,
    name: string,
    boundsPt: { left: number; top: number; width: number; height: number },
  ) => Promise<VbeFormDesignerSnapshot>;
  removeFormControl?: (project: string, component: string, controlName: string) => Promise<VbeFormDesignerSnapshot>;
  captureVbeWindow?: (target: 'designer' | 'main', project?: string, component?: string) => Promise<VbeWindowCapture>;
  focusVbeWindow?: (target: 'designer' | 'main' | 'code', project?: string, component?: string) => Promise<void>;
  dockVbeWindow?: (
    target: 'designer' | 'main',
    x: number,
    y: number,
    width: number,
    height: number,
    project?: string,
    component?: string,
  ) => Promise<void>;
  /** 可选：VBE 原生界面实时捕获间隔（毫秒）。默认 800；主要用于测试注入慢速/快速节奏。 */
  pollIntervalMs?: number;
  resolveTarget?: (uri: vscode.Uri) => { project: string; component: string } | undefined;
  onEvent?: (listener: (event: { type: string; [key: string]: unknown }) => void) => { dispose(): void };
}

export type FormVbeDepsSource = FormVbeDeps | VbeBridgeTransport;

function isFormDocument(document: vscode.TextDocument): boolean {
  return document.uri.scheme === 'file' && /\.frm$/i.test(document.uri.path);
}

function baseName(uri: vscode.Uri): string {
  return uri.path.split('/').pop() ?? uri.fsPath;
}

interface AnalyzedForm {
  model: FormDesign;
  notice?: string;
}

/** 优先使用设计段；没有设计段时按代码推断，并标记提示。 */
function analyzeForm(text: string, uri: vscode.Uri): AnalyzedForm {
  const parsed = parseFormDesign(text);
  if (parsed.root) { return { model: parsed }; }
  const name = baseName(uri).replace(/\.frm$/i, '');
  const inferred = inferFormDesignFromCode(text, name);
  if (inferred.root) { return { model: inferred, notice: t('form.inferred') }; }
  return { model: parsed };
}

function parseVbeResourceUri(uri: vscode.Uri): { project: string; component: string } | undefined {
  const parsed = parseVbeUri(uri.toString());
  if (parsed) { return { project: parsed.project, component: parsed.component }; }
  try {
    const url = new URL(uri.toString());
    if (url.protocol !== 'vbe:') { return undefined; }
    const project = decodeURIComponent(url.host || '');
    const segments = url.pathname.split('/').filter(Boolean).map(decodeURIComponent);
    if (!project || segments.length === 0) { return undefined; }
    const component = segments.join('/').replace(/\.frm$/i, '');
    return component ? { project, component } : undefined;
  } catch {
    return undefined;
  }
}

function sanitizePatch(raw: Record<string, unknown>): Record<string, FormPropertyValue> {
  const patch: Record<string, FormPropertyValue> = {};
  for (const [key, value] of Object.entries(raw)) {
    if (!ALLOWED_PROPERTIES.has(key.toLowerCase())) { continue; }
    if (typeof value === 'number') {
      if (Number.isFinite(value)) { patch[key] = value; }
    } else if (typeof value === 'boolean') {
      patch[key] = value;
    } else if (typeof value === 'string') {
      patch[key] = value.replace(/[\r\n]+/g, ' ');
    }
  }
  return patch;
}

function normalizeBounds(raw: unknown): Partial<ControlBoundsTwips> & { x?: number; y?: number; [key: string]: unknown } {
  if (!raw || typeof raw !== 'object') { return {}; }
  const record = raw as Record<string, unknown>;
  const numeric = (name: string): number | undefined => {
    const value = record[name];
    if (typeof value === 'number' && Number.isFinite(value)) { return value; }
    if (typeof value === 'string') {
      const parsed = parseNumericProperty(value, Number.NaN);
      if (Number.isFinite(parsed)) { return parsed; }
    }
    return undefined;
  };
  const bounds: Partial<ControlBoundsTwips> & { [key: string]: unknown } = {};
  const left = numeric('left') ?? numeric('x');
  const top = numeric('top') ?? numeric('y');
  const width = numeric('width');
  const height = numeric('height');
  if (left !== undefined) { bounds.left = left; }
  if (top !== undefined) { bounds.top = top; }
  if (width !== undefined) { bounds.width = width; }
  if (height !== undefined) { bounds.height = height; }
  return bounds;
}

function toVbeProperties(patch: Record<string, FormPropertyValue>): Record<string, unknown> {
  const result: Record<string, unknown> = {};
  for (const [key, value] of Object.entries(patch)) {
    const lower = key.toLowerCase();
    if (lower === 'left' || lower === 'top' || lower === 'width' || lower === 'height'
      || lower === 'clientwidth' || lower === 'clientheight') {
      const numeric = typeof value === 'number' ? value : parseNumericProperty(String(value), Number.NaN);
      if (Number.isFinite(numeric)) { result[key] = twipsToPoints(numeric); }
    } else if (lower === 'visible' || lower === 'enabled') {
      result[key] = value === true || value === 'True' || value === '-1' || value === 'true';
    } else if (lower === 'tabindex') {
      result[key] = typeof value === 'number' ? value : parseNumericProperty(String(value), 0);
    } else if (lower === 'backcolor' || lower === 'forecolor') {
      const numeric = typeof value === 'number' ? value : parseNumericProperty(String(value), Number.NaN);
      result[key] = Number.isFinite(numeric) ? numeric : value;
    } else {
      result[key] = value;
    }
  }
  return result;
}

function normalizeVbeDeps(source?: FormVbeDepsSource): FormVbeDeps | undefined {
  if (!source) { return undefined; }
  const wrapper = source as FormVbeDeps;
  const transport = wrapper.transport;
  if (transport) {
    return {
      ...wrapper,
      connect: wrapper.connect ?? (options => transport.connect(options)),
      getFormDesigner: wrapper.getFormDesigner ?? ((project, component) => transport.getFormDesigner(project, component)),
      setFormControl: wrapper.setFormControl
        ?? ((project, component, controlName, properties) => transport.setFormControl(project, component, controlName, properties)),
      addFormControl: wrapper.addFormControl
        ?? ((project, component, controlType, name, boundsPt) => transport.addFormControl(project, component, controlType, name, boundsPt)),
      removeFormControl: wrapper.removeFormControl
        ?? ((project, component, controlName) => transport.removeFormControl(project, component, controlName)),
      captureVbeWindow: wrapper.captureVbeWindow
        ?? ((target, project, component) => transport.captureVbeWindow(target, project, component)),
      focusVbeWindow: wrapper.focusVbeWindow
        ?? ((target, project, component) => transport.focusVbeWindow(target, project, component)),
      dockVbeWindow: wrapper.dockVbeWindow
        ?? ((target, x, y, width, height, project, component) => transport.dockVbeWindow(target, x, y, width, height, project, component)),
      onEvent: wrapper.onEvent
        ?? (listener => transport.onEvent(listener as Parameters<VbeBridgeTransport['onEvent']>[0])),
    };
  }
  return wrapper;
}

export class FormPreviewManager implements vscode.Disposable {
  private panel: vscode.WebviewPanel | undefined;
  private documentUri: string | undefined;
  private vbeUri: string | undefined;
  private vbeTarget: { project: string; component: string } | undefined;
  private timer: ReturnType<typeof setTimeout> | undefined;
  private vbeTimer: ReturnType<typeof setTimeout> | undefined;
  private messageDisposable: vscode.Disposable | undefined;
  private vbeSubscription: vscode.Disposable | undefined;
  private disposed = false;
  private vbeLive = true;
  private mode: 'designer' | 'vbe' | 'preview' = 'designer';
  private vbeOnline = false;
  private capturingFrame = false;
  private lastFramePostedAt: number | undefined;
  private readonly vbePollIntervalMs: number;
  private lastDesign: FormDesign | undefined;
  private readonly vbe: FormVbeDeps | undefined;

  constructor(vbe?: FormVbeDepsSource) {
    const resolved = normalizeVbeDeps(vbe);
    this.vbe = resolved;
    const interval = resolved?.pollIntervalMs;
    this.vbePollIntervalMs = typeof interval === 'number' && Number.isFinite(interval) && interval > 0
      ? interval
      : VBE_CAPTURE_INTERVAL_MS;
    if (resolved?.onEvent) {
      try {
        this.vbeSubscription = resolved.onEvent(event => { this.handleVbeEvent(event); });
      } catch {
        this.vbeSubscription = undefined;
      }
    }
  }

  isShowing(uri: vscode.Uri): boolean {
    const text = uri.toString();
    return this.panel !== undefined && (this.documentUri === text || this.vbeUri === text);
  }

  private ensurePanel(title: string): vscode.WebviewPanel {
    if (!this.panel) {
      const panel = vscode.window.createWebviewPanel(
        'vbadminxFormPreview',
        title,
        { viewColumn: vscode.ViewColumn.Beside, preserveFocus: true },
        { enableScripts: true, retainContextWhenHidden: true, localResourceRoots: [] },
      );
      this.panel = panel;
      panel.onDidDispose(() => this.reset());
      panel.onDidChangeViewState(() => {
        if (panel.visible) {
          this.updateNow();
          if (this.mode === 'vbe' && this.vbeLive) { this.syncVbePolling(); }
        }
      });
      this.messageDisposable = panel.webview.onDidReceiveMessage(message => {
        void this.handleMessage(message);
      });
    } else {
      this.panel.title = title;
      this.panel.reveal(vscode.ViewColumn.Beside, true);
    }
    return this.panel;
  }

  async show(resource?: vscode.Uri): Promise<void> {
    if (resource && resource.scheme === 'vbe') {
      await this.showVbeResource(resource);
      return;
    }
    const document = resource
      ? await vscode.workspace.openTextDocument(resource)
      : await this.activeFormDocument();
    if (!isFormDocument(document)) {
      throw new Error(t('form.openFailed', resource?.fsPath ?? '', t('form.noDesign')));
    }
    if (Buffer.byteLength(document.getText(), 'utf8') > MAX_BYTES) {
      void vscode.window.showWarningMessage(t('form.tooLarge'));
      return;
    }
    this.stopVbePolling();
    this.documentUri = document.uri.toString();
    this.vbeUri = undefined;
    this.lastFramePostedAt = undefined;
    this.vbeTarget = this.resolveVbeTarget(document.uri);
    const title = t('form.title', baseName(document.uri));
    const panel = this.ensurePanel(title);
    panel.title = title;
    this.render(document);
  }

  private async showVbeResource(resource: vscode.Uri): Promise<void> {
    const target = parseVbeResourceUri(resource);
    if (!target) {
      throw new Error(t('form.openFailed', resource.fsPath || resource.toString(), t('form.noDesign')));
    }
    if (!this.vbe?.getFormDesigner) {
      throw new Error('VBE bridge is not available for vbe: resources.');
    }
    const snapshot = await this.vbe.getFormDesigner(target.project, target.component);
    const model = vbeSnapshotToFormDesign(snapshot);
    this.stopVbePolling();
    this.documentUri = undefined;
    this.vbeTarget = target;
    this.vbeUri = resource.toString();
    this.vbeOnline = true;
    this.lastFramePostedAt = undefined;
    this.lastDesign = model;
    const title = t('form.title', `${target.component}.frm`);
    const panel = this.ensurePanel(title);
    panel.title = title;
    this.renderModel(model, title, undefined, target.component);
    if (this.mode === 'vbe') { this.syncVbePolling(); }
  }

  private resolveVbeTarget(uri: vscode.Uri): { project: string; component: string } | undefined {
    const resolved = this.vbe?.resolveTarget?.(uri);
    if (resolved) { return resolved; }
    if (uri.scheme !== 'file') { return undefined; }
    const component = baseName(uri).replace(/\.frm$/i, '');
    if (!component) { return undefined; }
    const folder = vscode.workspace.getWorkspaceFolder(uri);
    return { project: folder?.name ?? 'VBAProject', component };
  }

  /** 语言或设置变化后重建页面（保留同一面板）。 */
  reload(): void {
    if (!this.panel) { return; }
    if (this.documentUri) {
      const document = vscode.workspace.textDocuments.find(item => item.uri.toString() === this.documentUri);
      if (document) { this.render(document); return; }
    }
    if (this.vbeUri && this.vbeTarget && this.vbe?.getFormDesigner) {
      const target = this.vbeTarget;
      void this.vbe.getFormDesigner(target.project, target.component)
        .then(snapshot => {
          const model = vbeSnapshotToFormDesign(snapshot);
          this.lastDesign = model;
          const title = t('form.title', `${target.component}.frm`);
          this.renderModel(model, title, undefined, target.component);
          this.updateNow();
        })
        .catch(() => { /* 忽略后台刷新失败 */ });
    }
  }

  private render(document: vscode.TextDocument): void {
    if (!this.panel) { return; }
    const title = t('form.title', baseName(document.uri));
    const analyzed = analyzeForm(document.getText(), document.uri);
    this.renderModel(analyzed.model, title, analyzed.notice, baseName(document.uri).replace(/\.frm$/i, ''));
  }

  private renderModel(model: FormDesign, title: string, notice: string | undefined, formName: string): void {
    if (!this.panel) { return; }
    const nonce = randomUUID().replaceAll('-', '');
    this.lastDesign = model;
    this.panel.title = title;
    this.panel.webview.html = renderInteractiveFormPage(model, {
      nonce,
      title,
      hint: t('form.hint'),
      emptyText: t('form.noDesign'),
      notice: notice ?? '',
      mode: this.mode,
      formName,
      project: this.vbeTarget?.project,
      vbeConnected: this.isVbeConnected(),
    });
  }

  scheduleUpdate(document: vscode.TextDocument): void {
    if (!this.panel || this.documentUri !== document.uri.toString()) { return; }
    if (this.timer) { clearTimeout(this.timer); }
    this.timer = setTimeout(() => { this.timer = undefined; this.updateNow(); }, DEBOUNCE_MS);
  }

  /** 关闭与指定文档绑定的预览面板（文档关闭时调用）。 */
  closeFor(document: vscode.TextDocument): void {
    const text = document.uri.toString();
    if (this.documentUri === text || this.vbeUri === text) { this.panel?.dispose(); }
  }

  updateNow(): void {
    const panel = this.panel;
    if (!panel) { return; }
    if (this.documentUri) {
      const document = vscode.workspace.textDocuments.find(item => item.uri.toString() === this.documentUri);
      if (!document) { return; }
      const analyzed = analyzeForm(document.getText(), document.uri);
      const title = t('form.title', baseName(document.uri));
      const payload = buildRenderPayload(analyzed.model, title, t('form.noDesign'), analyzed.notice);
      this.lastDesign = analyzed.model;
      void panel.webview.postMessage({ type: 'render', ...payload });
      const formName = baseName(document.uri).replace(/\.frm$/i, '');
      const designer = buildDesignerPayload(analyzed.model, title, t('form.noDesign'), analyzed.notice, {
        formName,
        vbeConnected: this.isVbeConnected(),
        project: this.vbeTarget?.project,
        hint: t('form.hint'),
      });
      void panel.webview.postMessage({ type: 'designerPayload', ...designer });
      panel.title = title;
      return;
    }
    if (this.vbeTarget && this.lastDesign) {
      const title = t('form.title', `${this.vbeTarget.component}.frm`);
      const designer = buildDesignerPayload(this.lastDesign, title, t('form.noDesign'), undefined, {
        formName: this.vbeTarget.component,
        vbeConnected: this.isVbeConnected(),
        project: this.vbeTarget.project,
        hint: t('form.hint'),
      });
      void panel.webview.postMessage({ type: 'designerPayload', ...designer });
      panel.title = title;
    }
  }

  private postMessage(message: Record<string, unknown>): void {
    if (!this.panel) { return; }
    void this.panel.webview.postMessage(message);
  }

  private isVbeConnected(): boolean {
    if (!this.vbe) { return false; }
    if (this.vbeOnline) { return true; }
    if (typeof this.vbe.isConnected === 'function') { return this.vbe.isConnected(); }
    if (typeof this.vbe.isVbeConnected === 'function') { return this.vbe.isVbeConnected(); }
    return false;
  }

  private sendState(): void {
    this.updateNow();
    this.postMessage({ type: 'vbeStatus', connected: this.isVbeConnected() });
    if (this.mode === 'vbe' && this.vbe?.captureVbeWindow) {
      void this.captureFrame(true);
      this.syncVbePolling();
    }
  }

  /** 当前是否允许继续串行捕获轮询：必须未释放、面板存在、处于 VBE 模式、实时开启且已连接。 */
  private canPollVbe(): boolean {
    return !this.disposed
      && this.panel !== undefined
      && this.mode === 'vbe'
      && this.vbeLive
      && !!this.vbe?.captureVbeWindow
      && this.isVbeConnected();
  }

  private syncVbePolling(): void {
    if (!this.canPollVbe()) {
      this.stopVbePolling();
      return;
    }
    this.scheduleVbePoll();
  }

  /**
   * 串行 setTimeout 轮询：每次仅在一次 captureFrame 结束后再安排下一次。
   * capturingFrame 保护确保慢速 PowerShell 捕获不会叠加并发调用，也避免旧帧乱序覆盖新帧。
   */
  private scheduleVbePoll(): void {
    if (this.disposed || this.vbeTimer || this.capturingFrame) { return; }
    if (!this.canPollVbe()) { return; }
    this.vbeTimer = setTimeout(() => {
      this.vbeTimer = undefined;
      if (this.disposed || !this.canPollVbe()) { return; }
      if (this.capturingFrame) {
        // 手动刷新等捕获仍在进行：其 finally 会在结束后重新安排轮询，此处不并发启动。
        return;
      }
      void this.captureFrame(true);
    }, this.vbePollIntervalMs);
  }

  private stopVbePolling(): void {
    if (this.vbeTimer) {
      clearTimeout(this.vbeTimer);
      this.vbeTimer = undefined;
    }
  }

  private async captureFrame(silent: boolean): Promise<void> {
    const captureVbeWindow = this.vbe?.captureVbeWindow;
    if (!captureVbeWindow) {
      if (!silent) { this.postMessage({ type: 'vbeStatus', connected: false, message: 'VBE 桥接未配置。' }); }
      return;
    }
    if (this.disposed || this.capturingFrame) { return; }
    const target = this.vbeTarget;
    if (!target) {
      this.vbeOnline = false;
      this.stopVbePolling();
      if (!silent) { this.postMessage({ type: 'vbeStatus', connected: false, message: '无法确定 VBE 工程/组件。' }); }
      return;
    }
    this.capturingFrame = true;
    let failed = false;
    try {
      const capture = await captureVbeWindow('designer', target.project, target.component);
      if (this.disposed || this.vbeTarget !== target) { return; }
      this.vbeOnline = true;
      const capturedAt = Date.now();
      const previous = this.lastFramePostedAt;
      this.lastFramePostedAt = capturedAt;
      const intervalMs = previous !== undefined ? Math.max(0, capturedAt - previous) : 0;
      const fps = intervalMs > 0 ? Math.round((1000 / intervalMs) * 10) / 10 : 0;
      this.postMessage({
        type: 'vbeFrame',
        pngBase64: capture.pngBase64,
        width: capture.width,
        height: capture.height,
        title: capture.title,
        capturedAt,
        intervalMs,
        fps,
      });
      this.postMessage({ type: 'vbeStatus', connected: true });
    } catch (error) {
      failed = true;
      if (this.disposed || this.vbeTarget !== target) { return; }
      this.vbeOnline = false;
      this.stopVbePolling();
      this.postMessage({ type: 'vbeStatus', connected: false });
      if (!silent) {
        const message = error instanceof Error ? error.message : 'VBE 窗口捕获失败';
        this.postMessage({ type: 'vbeError', message });
      }
    } finally {
      this.capturingFrame = false;
      // 仅在成功且仍处于可轮询状态时安排下一次；失败/切换模式/释放/暂停后保留停止状态。
      if (!failed && !this.disposed && this.canPollVbe()) {
        this.scheduleVbePoll();
      }
    }
  }

  private async applyFullTextEdit(uri: vscode.Uri, newText: string): Promise<void> {
    const document = await vscode.workspace.openTextDocument(uri);
    const current = document.getText();
    if (current === newText) { return; }
    const edit = new vscode.WorkspaceEdit();
    const fullRange = new vscode.Range(document.positionAt(0), document.positionAt(current.length));
    edit.replace(uri, fullRange, newText);
    const applied = await vscode.workspace.applyEdit(edit);
    if (!applied) { throw new Error('WorkspaceEdit was not applied.'); }
  }

  private async handleUpdateControl(controlNameRaw: unknown, patchRaw: unknown): Promise<void> {
    const controlName = typeof controlNameRaw === 'string' ? controlNameRaw.trim() : '';
    if (!controlName || !patchRaw || typeof patchRaw !== 'object') { return; }
    const patch = sanitizePatch(patchRaw as Record<string, unknown>);
    if (Object.keys(patch).length === 0) { return; }

    let localChanged = false;
    if (this.documentUri) {
      const uri = vscode.Uri.parse(this.documentUri);
      const document = await vscode.workspace.openTextDocument(uri);
      const next = updateControlInFrmText(document.getText(), controlName, patch);
      if (next !== document.getText()) {
        await this.applyFullTextEdit(uri, next);
        localChanged = true;
      }
    }

    if (this.vbe?.setFormControl && this.vbeTarget) {
      try {
        const snapshot = await this.vbe.setFormControl(
          this.vbeTarget.project,
          this.vbeTarget.component,
          controlName === '__FORM__' ? '__FORM__' : controlName,
          toVbeProperties(patch),
        );
        this.vbeOnline = true;
        if (!this.documentUri && snapshot) {
          this.lastDesign = vbeSnapshotToFormDesign(snapshot);
          this.updateNow();
        }
      } catch (error) {
        if (!this.documentUri && !localChanged) { throw error; }
        if (this.isVbeConnected()) {
          const message = error instanceof Error ? error.message : 'VBE 同步失败';
          this.postMessage({ type: 'toast', severity: 'error', message });
        }
      }
    }
    if (!this.documentUri && !localChanged && !this.vbe?.setFormControl) {
      // 没有本地文档也没有 VBE 桥接时无操作。
    }
  }

  private async handleAddControl(controlTypeRaw: unknown, controlNameRaw: unknown, boundsRaw: unknown): Promise<void> {
    const controlType = typeof controlTypeRaw === 'string' ? controlTypeRaw.trim() : '';
    const controlName = typeof controlNameRaw === 'string' ? controlNameRaw.trim() : '';
    if (!controlType || !/^[A-Za-z_][A-Za-z0-9_]*$/.test(controlName)) { return; }
    const bounds = normalizeBounds(boundsRaw);
    const boundsTwips: Partial<ControlBoundsTwips> = {
      left: bounds.left,
      top: bounds.top,
      width: bounds.width,
      height: bounds.height,
    };

    let localChanged = false;
    if (this.documentUri) {
      const uri = vscode.Uri.parse(this.documentUri);
      const document = await vscode.workspace.openTextDocument(uri);
      const next = addControlToFrmText(document.getText(), controlType, controlName, boundsTwips);
      if (next !== document.getText()) {
        await this.applyFullTextEdit(uri, next);
        localChanged = true;
      }
    }

    if (this.vbe?.addFormControl && this.vbeTarget) {
      try {
        const boundsPt = {
          left: twipsToPoints(boundsTwips.left ?? 120),
          top: twipsToPoints(boundsTwips.top ?? 120),
          width: twipsToPoints(boundsTwips.width ?? 1800),
          height: twipsToPoints(boundsTwips.height ?? 480),
        };
        const snapshot = await this.vbe.addFormControl(
          this.vbeTarget.project,
          this.vbeTarget.component,
          controlType,
          controlName,
          boundsPt,
        );
        this.vbeOnline = true;
        if (!this.documentUri && snapshot) {
          this.lastDesign = vbeSnapshotToFormDesign(snapshot);
          this.updateNow();
        }
      } catch (error) {
        if (!this.documentUri && !localChanged) { throw error; }
        if (this.isVbeConnected()) {
          const message = error instanceof Error ? error.message : 'VBE 添加控件失败';
          this.postMessage({ type: 'toast', severity: 'error', message });
        }
      }
    }
  }

  private async handleRemoveControl(controlNameRaw: unknown): Promise<void> {
    const controlName = typeof controlNameRaw === 'string' ? controlNameRaw.trim() : '';
    if (!controlName) { return; }

    let localChanged = false;
    if (this.documentUri) {
      const uri = vscode.Uri.parse(this.documentUri);
      const document = await vscode.workspace.openTextDocument(uri);
      const next = removeControlFromFrmText(document.getText(), controlName);
      if (next !== document.getText()) {
        await this.applyFullTextEdit(uri, next);
        localChanged = true;
      }
    }

    if (this.vbe?.removeFormControl && this.vbeTarget) {
      try {
        const snapshot = await this.vbe.removeFormControl(
          this.vbeTarget.project,
          this.vbeTarget.component,
          controlName,
        );
        this.vbeOnline = true;
        if (!this.documentUri && snapshot) {
          this.lastDesign = vbeSnapshotToFormDesign(snapshot);
          this.updateNow();
        }
      } catch (error) {
        if (!this.documentUri && !localChanged) { throw error; }
        if (this.isVbeConnected()) {
          const message = error instanceof Error ? error.message : 'VBE 删除控件失败';
          this.postMessage({ type: 'toast', severity: 'error', message });
        }
      }
    }
  }

  private async handleOpenEvent(controlNameRaw: unknown, eventNameRaw: unknown): Promise<void> {
    const controlName = typeof controlNameRaw === 'string' ? controlNameRaw.trim() : '';
    if (!controlName) { return; }
    const eventName = typeof eventNameRaw === 'string' && /^[A-Za-z_][A-Za-z0-9_]*$/.test(eventNameRaw)
      ? eventNameRaw
      : 'Click';

    if (this.documentUri) {
      const uri = vscode.Uri.parse(this.documentUri);
      const document = await vscode.workspace.openTextDocument(uri);
      const handlerControl = controlName === '__FORM__' ? 'UserForm' : controlName;
      const { updatedText, line } = ensureEventHandlerInFrmText(document.getText(), handlerControl, eventName);
      if (updatedText !== document.getText()) {
        await this.applyFullTextEdit(uri, updatedText);
      }
      const updated = await vscode.workspace.openTextDocument(uri);
      const lineIndex = Math.max(0, Math.min(line, updated.lineCount - 1));
      const position = new vscode.Position(lineIndex, 0);
      const editor = await vscode.window.showTextDocument(updated, { preview: false });
      editor.selection = new vscode.Selection(position, position);
      editor.revealRange(new vscode.Range(position, position), vscode.TextEditorRevealType.InCenterIfOutsideViewport);
      return;
    }

    if (this.vbeTarget && this.vbe?.focusVbeWindow) {
      await this.vbe.focusVbeWindow('code', this.vbeTarget.project, this.vbeTarget.component);
      return;
    }
    this.postMessage({ type: 'toast', severity: 'error', message: '无法打开 VBE 代码窗口：未配置 VBE 桥接。' });
  }

  private async focusVbe(boundsRaw: unknown): Promise<void> {
    if (!this.vbeTarget) {
      this.postMessage({ type: 'vbeError', message: '无法确定 VBE 工程/组件。' });
      return;
    }
    const { project, component } = this.vbeTarget;
    let acted = false;
    if (this.vbe?.focusVbeWindow) {
      await this.vbe.focusVbeWindow('designer', project, component);
      acted = true;
    }
    if (this.vbe?.dockVbeWindow) {
      const bounds = normalizeBounds(boundsRaw);
      if (bounds.left !== undefined && bounds.top !== undefined && bounds.width !== undefined && bounds.height !== undefined) {
        await this.vbe.dockVbeWindow(
          'designer',
          Math.round(bounds.left),
          Math.round(bounds.top),
          Math.round(bounds.width),
          Math.round(bounds.height),
          project,
          component,
        );
        acted = true;
      } else if (!acted) {
        await this.vbe.dockVbeWindow('designer', 0, 0, 800, 600, project, component);
        acted = true;
      }
    }
    if (!acted) {
      this.postMessage({ type: 'vbeError', message: '未配置 VBE 窗口前置/贴靠能力。' });
      return;
    }
    this.vbeOnline = true;
  }

  private async openVbeCode(): Promise<void> {
    if (!this.vbe?.focusVbeWindow || !this.vbeTarget) {
      this.postMessage({ type: 'vbeError', message: '未配置 VBE 代码窗口能力。' });
      return;
    }
    await this.vbe.focusVbeWindow('code', this.vbeTarget.project, this.vbeTarget.component);
  }

  private async connectVbe(): Promise<void> {
    if (!this.vbe || typeof this.vbe.connect !== 'function') {
      this.postMessage({ type: 'vbeStatus', connected: false, message: '当前未配置 VBE 桥接依赖。' });
      return;
    }
    const result = await this.vbe.connect({ launchIfMissing: true });
    const connected = typeof result === 'object' && result !== null && 'connected' in result
      ? Boolean((result as { connected?: unknown }).connected)
      : true;
    if (connected) { this.vbeOnline = true; } else { this.vbeOnline = false; }
    this.postMessage({ type: 'vbeStatus', connected: connected || this.isVbeConnected() });
    if (this.mode === 'vbe' && connected) {
      this.syncVbePolling();
      await this.captureFrame(false);
    }
  }

  private handleVbeEvent(event: { type: string; [key: string]: unknown }): void {
    if (event.type === 'connected') {
      this.vbeOnline = true;
      this.postMessage({ type: 'vbeStatus', connected: true });
      if (this.mode === 'vbe') { this.syncVbePolling(); void this.captureFrame(true); }
      return;
    }
    if (event.type === 'disconnected') {
      this.vbeOnline = false;
      this.stopVbePolling();
      this.postMessage({ type: 'vbeStatus', connected: false });
      return;
    }
    if (event.type === 'changes') {
      const changes = Array.isArray(event.changes) ? event.changes as Array<Record<string, unknown>> : [];
      const target = this.vbeTarget;
      if (!target) { return; }
      const designerChanged = changes.some(change => change.kind === 'designerChanged'
        && change.project === target.project && change.component === target.component);
      if (designerChanged && this.vbe?.getFormDesigner) {
        void this.vbe.getFormDesigner(target.project, target.component)
          .then(snapshot => {
            if (!this.documentUri) {
              this.lastDesign = vbeSnapshotToFormDesign(snapshot);
              this.updateNow();
            } else if (this.mode === 'vbe') {
              void this.captureFrame(true);
            }
          })
          .catch(() => { /* 忽略刷新失败 */ });
      }
    }
  }

  private async handleMessage(raw: unknown): Promise<void> {
    if (!raw || typeof raw !== 'object') { return; }
    const message = raw as Record<string, unknown>;
    const type = typeof message.type === 'string' ? message.type : '';
    try {
      switch (type) {
        case 'ready':
          this.sendState();
          break;
        case 'setMode': {
          const mode = message.mode;
          if (mode === 'designer' || mode === 'vbe' || mode === 'preview') {
            this.mode = mode;
            if (mode === 'vbe') {
              if (this.vbe?.captureVbeWindow) { await this.captureFrame(true); }
              this.syncVbePolling();
            } else {
              this.stopVbePolling();
            }
          }
          break;
        }
        case 'setVbeLive': {
          this.vbeLive = message.enabled !== false;
          if (this.mode === 'vbe' && this.vbeLive) {
            if (this.vbe?.captureVbeWindow) { await this.captureFrame(true); }
            this.syncVbePolling();
          } else {
            this.stopVbePolling();
          }
          break;
        }
        case 'vbeRefresh':
          await this.captureFrame(false);
          break;
        case 'vbeFocus':
          await this.focusVbe(message.bounds);
          break;
        case 'vbeShowCodeWindow':
          await this.openVbeCode();
          break;
        case 'vbeConnect':
          await this.connectVbe();
          break;
        case 'updateControl':
          await this.handleUpdateControl(message.controlName, message.patch);
          break;
        case 'addControl':
          await this.handleAddControl(message.controlType, message.controlName, message.boundsTwips);
          break;
        case 'removeControl':
          await this.handleRemoveControl(message.controlName);
          break;
        case 'openEvent':
          await this.handleOpenEvent(message.controlName, message.eventName);
          break;
        default:
          break;
      }
    } catch (error) {
      const text = error instanceof Error ? error.message : t('error.generic');
      this.postMessage({ type: 'toast', severity: 'error', message: text });
    }
  }

  private async activeFormDocument(): Promise<vscode.TextDocument> {
    const editor = vscode.window.activeTextEditor;
    if (editor && isFormDocument(editor.document)) { return editor.document; }
    throw new Error(t('form.openFailed', '', t('form.noDesign')));
  }

  private reset(): void {
    if (this.timer) { clearTimeout(this.timer); this.timer = undefined; }
    this.stopVbePolling();
    if (this.messageDisposable) { this.messageDisposable.dispose(); this.messageDisposable = undefined; }
    this.panel = undefined;
    this.documentUri = undefined;
    this.vbeUri = undefined;
  }

  dispose(): void {
    if (this.disposed) { return; }
    this.disposed = true;
    if (this.timer) { clearTimeout(this.timer); this.timer = undefined; }
    this.stopVbePolling();
    if (this.messageDisposable) { this.messageDisposable.dispose(); this.messageDisposable = undefined; }
    this.vbeSubscription?.dispose();
    this.vbeSubscription = undefined;
    this.panel?.dispose();
    this.panel = undefined;
    this.documentUri = undefined;
    this.vbeUri = undefined;
  }
}

export function registerFormPreview(context: vscode.ExtensionContext, vbeDeps?: FormVbeDepsSource): void {
  const manager = new FormPreviewManager(vbeDeps);
  const report = (error: unknown): void => {
    if (error instanceof vscode.CancellationError) { return; }
    const message = error instanceof Error ? error.message : t('error.generic');
    void vscode.window.showErrorMessage(t('error.prefix', message));
  };
  context.subscriptions.push(
    manager,
    vscode.commands.registerCommand('vbadminx.previewForm', async (resource?: vscode.Uri) => {
      try { await manager.show(resource instanceof vscode.Uri ? resource : undefined); }
      catch (error) { report(error); }
    }),
    vscode.commands.registerCommand('vbadminx.openFormDesigner', async (resource?: unknown, componentArg?: unknown) => {
      try {
        if (typeof resource === 'string' && typeof componentArg === 'string') {
          const project = resource.trim();
          const component = componentArg.trim().replace(/\.frm$/i, '');
          if (project && component) {
            const uri = vscode.Uri.parse(`vbe:/${encodeURIComponent(project)}/${encodeURIComponent(component)}.frm`);
            await manager.show(uri);
            return;
          }
        }
        if (resource instanceof vscode.Uri) {
          await manager.show(resource);
          return;
        }
        if (resource && typeof resource === 'object') {
          const value = resource as {
            project?: unknown; component?: unknown;
            projectName?: unknown; componentName?: unknown;
            uri?: unknown; resourceUri?: unknown; vbeUri?: unknown; localUri?: unknown;
          };
          const openCandidate = async (candidate: unknown): Promise<boolean> => {
            if (typeof candidate !== 'string' || !candidate.trim()) { return false; }
            const text = candidate.trim();
            if (/^vbe:/i.test(text)) { await manager.show(vscode.Uri.parse(text)); return true; }
            if (/^file:/i.test(text)) { await manager.show(vscode.Uri.parse(text)); return true; }
            if (/\.frm$/i.test(text)) { await manager.show(vscode.Uri.file(text)); return true; }
            return false;
          };
          if (value.resourceUri instanceof vscode.Uri) { await manager.show(value.resourceUri); return; }
          if (value.uri instanceof vscode.Uri) { await manager.show(value.uri); return; }
          if (await openCandidate(value.vbeUri)) { return; }
          if (await openCandidate(value.localUri)) { return; }
          if (await openCandidate(value.uri)) { return; }
          const project = typeof value.project === 'string'
            ? value.project
            : typeof value.projectName === 'string' ? value.projectName : undefined;
          const componentRaw = typeof value.component === 'string'
            ? value.component
            : typeof value.componentName === 'string' ? value.componentName : undefined;
          if (project && componentRaw) {
            const component = componentRaw.replace(/\.frm$/i, '');
            const uri = vscode.Uri.parse(`vbe:/${encodeURIComponent(project)}/${encodeURIComponent(component)}.frm`);
            await manager.show(uri);
            return;
          }
        }
        if (typeof resource === 'string') {
          const text = resource.trim();
          if (/^vbe:/i.test(text) || /\.frm$/i.test(text)) {
            const parsed = vscode.Uri.parse(text);
            await manager.show(parsed.scheme === 'vbe' ? parsed : vscode.Uri.file(text));
            return;
          }
        }
        const editor = vscode.window.activeTextEditor;
        if (editor && (editor.document.uri.scheme === 'vbe' || isFormDocument(editor.document))) {
          await manager.show(editor.document.uri);
          return;
        }
        throw new Error(t('form.onlyFrm'));
      } catch (error) { report(error); }
    }),
    vscode.workspace.onDidChangeTextDocument(event => manager.scheduleUpdate(event.document)),
    vscode.workspace.onDidCloseTextDocument(document => manager.closeFor(document)),
    vscode.workspace.onDidChangeConfiguration(event => {
      if (event.affectsConfiguration('vbadminx.language')) { manager.reload(); }
    }),
  );
}
