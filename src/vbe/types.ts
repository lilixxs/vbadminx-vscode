import { createHash } from 'node:crypto';
import type { ModuleKind } from '../language/model';

export type VbeConnectionStatus = 'disconnected' | 'connecting' | 'connected' | 'error';

export type VbeComponentKind = ModuleKind; // 'standard' | 'class' | 'document' | 'form'

export interface VbeReferenceInfo {
  name: string;
  description: string;
  guid: string;
  major: number;
  minor: number;
  fullPath: string;
  isBroken: boolean;
  builtIn: boolean;
}

export interface VbeProcedureInfo {
  name: string;
  kind: 'sub' | 'function' | 'property';
  startLine: number;
  lineCount: number;
}

export interface VbeComponentInfo {
  name: string;
  kind: VbeComponentKind;
  vbeType: number; // 1=StdModule, 2=ClassModule, 3=MSForm, 100=Document
  lineCount: number;
  sheetName?: string;
  sheetVisible?: number;
  hasOpenDesigner?: boolean;
  hasOpenCodePane?: boolean;
  codeHash?: string;
  designerHash?: string;
  procedures?: VbeProcedureInfo[];
}

export interface VbeProjectInfo {
  name: string;
  fileName: string;
  protection: number; // 0 = none, 1 = locked
  components: VbeComponentInfo[];
  references: VbeReferenceInfo[];
}

export interface VbeConnectOptions {
  workbookPath?: string;
  launchIfMissing?: boolean;
}

export interface VbeConnectResult {
  connected: boolean;
  hostApp: string;
  hostVersion: string;
  pid?: number;
  projects: VbeProjectInfo[];
  message?: string;
}

export interface VbeComponentCodeResult {
  project: string;
  component: string;
  kind: VbeComponentKind;
  vbeType: number;
  code: string;
  codeHash: string;
}

export interface VbeMacroResult {
  ok: boolean;
  value?: string;
  valueType?: string;
  output?: string;
  errorNumber?: number;
  errorDescription?: string;
}

export interface VbeImmediateResult {
  ok: boolean;
  output: string;
  valueType?: string;
  errorNumber?: number;
  errorDescription?: string;
}

export interface VbeFormControlInfo {
  name: string;
  type: string;
  progId?: string;
  leftPt: number;
  topPt: number;
  widthPt: number;
  heightPt: number;
  caption?: string;
  text?: string;
  value?: string;
  visible: boolean;
  enabled: boolean;
  tabIndex: number;
  backColor?: number;
  foreColor?: number;
  fontName?: string;
  fontSize?: number;
  fontBold?: boolean;
  fontItalic?: boolean;
}

export interface VbeFormDesignerSnapshot {
  project: string;
  component: string;
  caption: string;
  widthPt: number;
  heightPt: number;
  backColor?: number;
  foreColor?: number;
  hwnd?: number;
  designerHash: string;
  controls: VbeFormControlInfo[];
}

export interface VbeWindowCapture {
  target: 'designer' | 'main';
  hwnd: number;
  title: string;
  width: number;
  height: number;
  pngBase64: string;
}

export type VbeSyncMode = 'realtime' | 'onSave' | 'manual';

export interface VbeSyncMapping {
  project: string;
  component: string;
  kind: VbeComponentKind;
  localUri?: string;
  vbeUri: string;
  lastSyncedHash: string;
  lastDirection: 'vbeToLocal' | 'localToVbe' | 'initial';
  syncedAt: number;
}

export interface VbeSyncConflict {
  project: string;
  component: string;
  localUri: string;
  vbeCode: string;
  localCode: string;
  detectedAt: number;
}

export interface VbePollChange {
  kind: 'codeChanged' | 'designerChanged' | 'componentAdded' | 'componentRemoved' | 'projectStructureChanged';
  project: string;
  component?: string;
  componentKind?: VbeComponentKind;
  code?: string;
  codeHash?: string;
  designerHash?: string;
}

export type VbeBridgeEvent =
  | { type: 'connected'; result: VbeConnectResult }
  | { type: 'disconnected'; reason?: string }
  | { type: 'changes'; changes: VbePollChange[]; projects: VbeProjectInfo[] }
  | { type: 'error'; message: string };

export interface VbeBridgeTransport {
  connect(options?: VbeConnectOptions): Promise<VbeConnectResult>;
  disconnect(): Promise<void>;
  listProjects(): Promise<VbeProjectInfo[]>;
  getComponentCode(project: string, component: string): Promise<VbeComponentCodeResult>;
  setComponentCode(project: string, component: string, bodyCode: string): Promise<{ codeHash: string }>;
  addComponent(project: string, kind: VbeComponentKind, name?: string): Promise<VbeComponentInfo>;
  removeComponent(project: string, component: string): Promise<void>;
  renameComponent(project: string, oldName: string, newName: string): Promise<void>;
  runMacro(project: string, component: string, procedure: string, args?: unknown[]): Promise<VbeMacroResult>;
  evalImmediate(project: string, expression: string): Promise<VbeImmediateResult>;
  getFormDesigner(project: string, component: string): Promise<VbeFormDesignerSnapshot>;
  setFormControl(project: string, component: string, controlName: string | '__FORM__', properties: Record<string, unknown>): Promise<VbeFormDesignerSnapshot>;
  addFormControl(project: string, component: string, controlType: string, name: string, boundsPt: { left: number; top: number; width: number; height: number }): Promise<VbeFormDesignerSnapshot>;
  removeFormControl(project: string, component: string, controlName: string): Promise<VbeFormDesignerSnapshot>;
  captureVbeWindow(target: 'designer' | 'main', project?: string, component?: string): Promise<VbeWindowCapture>;
  focusVbeWindow(target: 'designer' | 'main' | 'code', project?: string, component?: string): Promise<void>;
  dockVbeWindow(target: 'designer' | 'main', x: number, y: number, width: number, height: number, project?: string, component?: string): Promise<void>;
  pollChanges(): Promise<{ changes: VbePollChange[]; projects: VbeProjectInfo[] }>;
  onEvent(listener: (event: VbeBridgeEvent) => void): { dispose(): void };
  dispose(): void;
}

export function vbeTypeToKind(vbeType: number): VbeComponentKind {
  if (vbeType === 2) { return 'class'; }
  if (vbeType === 3) { return 'form'; }
  if (vbeType === 100) { return 'document'; }
  return 'standard';
}

export function kindToVbeType(kind: VbeComponentKind): number {
  if (kind === 'class') { return 2; }
  if (kind === 'form') { return 3; }
  if (kind === 'document') { return 100; }
  return 1;
}

export function kindToExtension(kind: VbeComponentKind): '.bas' | '.cls' | '.frm' {
  if (kind === 'form') { return '.frm'; }
  if (kind === 'class' || kind === 'document') { return '.cls'; }
  return '.bas';
}

export function computeVbeHash(text: string): string {
  const normalized = text.replace(/\r\n/g, '\n').trimEnd();
  return createHash('sha256').update(normalized, 'utf8').digest('hex').slice(0, 16);
}

export function pointsToTwips(points: number): number {
  return Math.round(points * 20);
}

export function twipsToPoints(twips: number): number {
  return Math.round((twips / 20) * 100) / 100;
}

/**
 * 分离导出的 VBE 头（VERSION / Begin...End / Attribute）与纯代码正文。
 * 写入 VBE CodeModule 时必须剔除导出头；写回本地 .bas/.cls/.frm 时需保留或合并原导出头。
 */
export function splitVbeHeadersAndBody(text: string): { header: string; body: string; eol: '\r\n' | '\n' } {
  const eol: '\r\n' | '\n' = text.includes('\r\n') ? '\r\n' : '\n';
  const lines = text.split(/\r?\n/);
  let index = 0;

  if (index < lines.length && /^VERSION\s+\d+(?:\.\d+)?(?:\s+CLASS)?\s*$/i.test(lines[index]!.trim())) {
    index++;
  }

  let beginDepth = 0;
  while (index < lines.length) {
    const trimmed = lines[index]!.trim();
    if (!trimmed) {
      let lookahead = index + 1;
      while (lookahead < lines.length && !lines[lookahead]!.trim()) { lookahead++; }
      const nextTrimmed = lines[lookahead]?.trim() ?? '';
      if (/^(?:BEGIN\b|Attribute\s+VB_)/i.test(nextTrimmed)) {
        index = lookahead;
        continue;
      }
      break;
    }
    if (beginDepth === 0 && /^BEGIN\b/i.test(trimmed)) {
      beginDepth = 1;
      index++;
      continue;
    }
    if (beginDepth > 0) {
      if (/^(?:BEGIN|BEGINPROPERTY)\b/i.test(trimmed)) { beginDepth++; }
      else if (/^(?:END|ENDPROPERTY)\b/i.test(trimmed)) { beginDepth--; }
      index++;
      continue;
    }
    if (/^MULTIUSE\s*=/i.test(trimmed)) {
      index++;
      continue;
    }
    if (/^Attribute\s+VB_/i.test(trimmed)) {
      index++;
      continue;
    }
    break;
  }

  const header = lines.slice(0, index).join(eol);
  const body = lines.slice(index).join(eol);
  return { header, body, eol };
}

export function stripVbeHeaders(text: string): string {
  return splitVbeHeadersAndBody(text).body;
}

export function mergeVbeHeadersAndBody(existingFileText: string, newBody: string): string {
  const { header, eol } = splitVbeHeadersAndBody(existingFileText);
  const normalizedBody = newBody.replace(/\r?\n/g, eol);
  if (!header) { return normalizedBody; }
  return normalizedBody ? `${header}${eol}${normalizedBody}` : header;
}

export function buildVbeUri(project: string, component: string, kind: VbeComponentKind): string {
  const ext = kindToExtension(kind);
  return `vbe:/${encodeURIComponent(project)}/${encodeURIComponent(component)}${ext}`;
}

export function parseVbeUri(uriText: string): { project: string; component: string; extension: string } | undefined {
  let parsed: URL;
  try {
    parsed = new URL(uriText);
  } catch {
    return undefined;
  }
  if (parsed.protocol !== 'vbe:') { return undefined; }
  const segments = parsed.pathname.split('/').filter(Boolean).map(decodeURIComponent);
  if (segments.length < 2) { return undefined; }
  const project = segments[0]!;
  const fileName = segments.slice(1).join('/');
  const match = /^(.+)(\.(?:bas|cls|frm))$/i.exec(fileName);
  if (!match) { return { project, component: fileName, extension: '' }; }
  return { project, component: match[1]!, extension: match[2]!.toLowerCase() };
}
