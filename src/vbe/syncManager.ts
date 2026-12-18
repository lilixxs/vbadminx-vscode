import { promises as fs, type Dirent } from 'node:fs';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { parseFormDesign, parseNumericProperty, resolveControlType, type FormControl, type FormDesign } from '../formDesign';
import {
  addControlToFrmText,
  removeControlFromFrmText,
  updateControlInFrmText,
  type FormPropertyValue,
} from '../formDesigner';
import {
  buildVbeUri,
  computeVbeHash,
  kindToExtension,
  mergeVbeHeadersAndBody,
  pointsToTwips,
  stripVbeHeaders,
  twipsToPoints,
  type VbeComponentInfo,
  type VbeComponentKind,
  type VbeFormControlInfo,
  type VbeFormDesignerSnapshot,
  type VbePollChange,
  type VbeProjectInfo,
  type VbeSyncConflict,
  type VbeSyncMapping,
  type VbeSyncMode,
} from './types';
import { errorMessage, type VbeComponentRenameEvent, type VbeManager } from './bridge';

/* -------------------------------------------------------------------------- */
/* Host abstraction (works in plain Node tests and VS Code)                   */
/* -------------------------------------------------------------------------- */

export interface VbeSyncHost {
  readText(uri: string): Promise<string | undefined>;
  writeText(uri: string, text: string): Promise<void>;
}

type VscodeModule = typeof import('vscode');
let cachedVscode: VscodeModule | undefined | null = null;

function tryGetVscode(): VscodeModule | undefined {
  if (cachedVscode !== null) {
    return cachedVscode ?? undefined;
  }
  try {
    cachedVscode = require('vscode') as VscodeModule;
  } catch {
    cachedVscode = null;
  }
  return cachedVscode ?? undefined;
}

/**
 * Default host: prefers open VS Code TextDocuments (so unsaved realtime edits are
 * observed), otherwise reads/writes local files on disk.
 */
export class DefaultVbeSyncHost implements VbeSyncHost {
  constructor(private readonly vscodeOverride?: VscodeModule) {}

  private getVscode(): VscodeModule | undefined {
    return this.vscodeOverride ?? tryGetVscode();
  }

  async readText(uri: string): Promise<string | undefined> {
    const vs = this.getVscode();
    if (vs?.workspace?.textDocuments) {
      const document = vs.workspace.textDocuments.find(item => item.uri.toString() === uri);
      if (document) {
        return document.getText();
      }
    }
    try {
      return await fs.readFile(fileURLToPath(uri), 'utf8');
    } catch {
      return undefined;
    }
  }

  async writeText(uri: string, text: string): Promise<void> {
    const vs = this.getVscode();
    if (vs?.workspace?.textDocuments) {
      const document = vs.workspace.textDocuments.find(item => item.uri.toString() === uri);
      if (document) {
        const current = document.getText();
        if (current === text) {
          return;
        }
        const edit = new vs.WorkspaceEdit();
        edit.replace(
          document.uri,
          new vs.Range(document.positionAt(0), document.positionAt(current.length)),
          text,
        );
        const applied = await vs.workspace.applyEdit(edit);
        if (!applied) {
          throw new Error(`无法应用 VBE 同步编辑（${uri}）。`);
        }
        if (!document.isUntitled) {
          const saved = await document.save();
          if (saved === false) {
            throw new Error(`无法保存 VBE 同步文档（${uri}）。`);
          }
        }
        return;
      }
    }
    if (vs?.workspace?.fs?.writeFile) {
      try {
        await vs.workspace.fs.writeFile(vs.Uri.parse(uri), new TextEncoder().encode(text));
        return;
      } catch {
        // fall back to node fs (for example when parent folder does not exist yet)
      }
    }
    const target = fileURLToPath(uri);
    await fs.mkdir(path.dirname(target), { recursive: true });
    await fs.writeFile(target, text, 'utf8');
  }
}

/* -------------------------------------------------------------------------- */
/* Header helpers                                                             */
/* -------------------------------------------------------------------------- */

function normalizeLocalUri(uri: string): string {
  try {
    let filePath = fileURLToPath(uri);
    if (process.platform === 'win32') {
      filePath = filePath.replace(/^[a-z]:/, value => value.toUpperCase());
    }
    return pathToFileURL(filePath).href;
  } catch {
    return uri;
  }
}

function mappingKey(project: string, component: string): string {
  return `${project.toLowerCase()}\u0000${component.toLowerCase()}`;
}

const IGNORED_DIRS = new Set(['node_modules', '.git', '.svn', '.vscode', '.vscode-test', 'dist', 'output']);

interface ScannedLocalFile {
  uri: string;
  path: string;
  name: string;
  extension: string;
  kind: VbeComponentKind;
}

async function scanVbeFiles(root: string): Promise<ScannedLocalFile[]> {
  const results: ScannedLocalFile[] = [];
  const walk = async (directory: string): Promise<void> => {
    let entries: Dirent[];
    try {
      entries = await fs.readdir(directory, { withFileTypes: true });
    } catch {
      return;
    }
    entries.sort((a, b) => a.name.localeCompare(b.name));
    for (const entry of entries) {
      const fullPath = path.join(directory, entry.name);
      if (entry.isDirectory()) {
        if (IGNORED_DIRS.has(entry.name) || entry.name.startsWith('.')) {
          continue;
        }
        await walk(fullPath);
        continue;
      }
      if (!entry.isFile() || !/\.(bas|cls|frm)$/i.test(entry.name)) {
        continue;
      }
      const extension = path.extname(entry.name).toLowerCase();
      const kind: VbeComponentKind = extension === '.bas' ? 'standard' : extension === '.frm' ? 'form' : 'class';
      results.push({
        uri: normalizeLocalUri(pathToFileURL(fullPath).href),
        path: fullPath,
        name: entry.name.slice(0, -extension.length),
        extension,
        kind,
      });
    }
  };
  await walk(path.resolve(root));
  return results;
}

function defaultVbeHeader(componentName: string, kind: VbeComponentKind): string {
  const nameAttribute = `Attribute VB_Name = "${componentName}"`;
  if (kind === 'standard' || kind === 'document') {
    return `${nameAttribute}\r\n`;
  }
  if (kind === 'class') {
    return [
      'VERSION 1.0 CLASS',
      'BEGIN',
      '  MultiUse = -1  \'True',
      'END',
      nameAttribute,
      'Attribute VB_GlobalNameSpace = False',
      'Attribute VB_Creatable = False',
      'Attribute VB_PredeclaredId = False',
      'Attribute VB_Exposed = False',
      '',
    ].join('\r\n');
  }
  return [
    'VERSION 5.00',
    `Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ${componentName} `,
    `   Caption         =   "${componentName}"`,
    '   ClientHeight    =   3000',
    '   ClientLeft      =   30',
    '   ClientTop       =   390',
    '   ClientWidth     =   6000',
    '   StartUpPosition =   1  \'CenterOwner',
    'End',
    nameAttribute,
    'Attribute VB_GlobalNameSpace = False',
    'Attribute VB_Creatable = False',
    'Attribute VB_PredeclaredId = True',
    'Attribute VB_Exposed = False',
    '',
  ].join('\r\n');
}

/* -------------------------------------------------------------------------- */
/* Form designer rendering / parsing helpers                                  */
/* -------------------------------------------------------------------------- */

function escapeVbaString(value: string): string {
  return value.replace(/"/g, '""');
}

function formatOleColor(value: number): string {
  const unsigned = value >>> 0;
  return `&H${unsigned.toString(16).toUpperCase().padStart(8, '0')}&`;
}

function twipsText(points: number): string {
  return String(Math.round(points * 20));
}

function round2(value: number): number {
  return Math.round(value * 100) / 100;
}

function renderControlLines(control: VbeFormControlInfo, indentLevel: number): string[] {
  const pad = ' '.repeat(indentLevel * 3);
  const propPad = ' '.repeat((indentLevel + 1) * 3);
  const lines: string[] = [];
  let vbType: string;
  if (control.progId && control.progId.includes('.')) {
    vbType = control.progId.replace(/^Forms\./i, 'VB.').replace(/\.1$/i, '');
  } else if (control.type.includes('.')) {
    vbType = control.type;
  } else {
    vbType = `VB.${control.type}`;
  }
  lines.push(`${pad}Begin ${vbType} ${control.name} `);
  if (control.caption !== undefined) {
    lines.push(`${propPad}Caption         =   "${escapeVbaString(control.caption)}"`);
  }
  if (control.text !== undefined && control.type !== 'Label' && control.type !== 'CommandButton') {
    lines.push(`${propPad}Text            =   "${escapeVbaString(control.text)}"`);
  }
  if (control.backColor !== undefined) {
    lines.push(`${propPad}BackColor       =   ${formatOleColor(control.backColor)}`);
  }
  if (control.enabled === false) {
    lines.push(`${propPad}Enabled         =   0  'False`);
  }
  if (control.foreColor !== undefined) {
    lines.push(`${propPad}ForeColor       =   ${formatOleColor(control.foreColor)}`);
  }
  lines.push(`${propPad}Height          =   ${twipsText(control.heightPt)}`);
  lines.push(`${propPad}Left            =   ${twipsText(control.leftPt)}`);
  lines.push(`${propPad}TabIndex        =   ${Math.round(control.tabIndex)}`);
  lines.push(`${propPad}Top             =   ${twipsText(control.topPt)}`);
  if (control.visible === false) {
    lines.push(`${propPad}Visible         =   0  'False`);
  }
  lines.push(`${propPad}Width           =   ${twipsText(control.widthPt)}`);
  if (
    control.fontName !== undefined
    || control.fontSize !== undefined
    || control.fontBold !== undefined
    || control.fontItalic !== undefined
  ) {
    lines.push(`${propPad}BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} `);
    lines.push(`${propPad}   Name            =   "${escapeVbaString(control.fontName ?? 'Tahoma')}"`);
    lines.push(`${propPad}   Size            =   ${control.fontSize ?? 9}`);
    lines.push(`${propPad}   Charset         =   134`);
    lines.push(`${propPad}   Weight          =   ${control.fontBold ? 700 : 400}`);
    lines.push(`${propPad}   Underline       =   0   'False`);
    lines.push(`${propPad}   Italic          =   ${control.fontItalic ? -1 : 0}   '${control.fontItalic ? 'True' : 'False'}`);
    lines.push(`${propPad}   Strikethrough   =   0   'False`);
    lines.push(`${propPad}EndProperty`);
  }
  lines.push(`${pad}End`);
  return lines;
}

function renderFormDesignBlock(snapshot: VbeFormDesignerSnapshot, componentName: string, eol: string): string {
  const lines: string[] = [];
  lines.push('VERSION 5.00');
  lines.push(`Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ${componentName} `);
  lines.push(`   Caption         =   "${escapeVbaString(snapshot.caption)}"`);
  if (snapshot.backColor !== undefined) {
    lines.push(`   BackColor       =   ${formatOleColor(snapshot.backColor)}`);
  }
  lines.push(`   ClientHeight    =   ${twipsText(snapshot.heightPt)}`);
  lines.push('   ClientLeft      =   30');
  lines.push('   ClientTop       =   390');
  lines.push(`   ClientWidth     =   ${twipsText(snapshot.widthPt)}`);
  if (snapshot.foreColor !== undefined) {
    lines.push(`   ForeColor       =   ${formatOleColor(snapshot.foreColor)}`);
  }
  lines.push('   StartUpPosition =   1  \'CenterOwner');
  for (const control of snapshot.controls) {
    lines.push(...renderControlLines(control, 1));
  }
  lines.push('End');
  return lines.join(eol);
}

function normalizePatchedEqualsSpacing(text: string, propertyNames: string[]): string {
  if (propertyNames.length === 0) {
    return text;
  }
  const names = new Set(propertyNames.map(name => name.toLowerCase()));
  return text.replace(/^([ \t]*([A-Za-z][A-Za-z0-9_.]*)[ \t]*=) (?=\S)/gm, (match, prefix: string, name: string) => {
    return names.has(name.toLowerCase()) ? `${prefix}   ` : match;
  });
}

function applyFormPropertyPatch(
  text: string,
  selector: string,
  patch: Record<string, FormPropertyValue | undefined>,
): string {
  const keys = Object.keys(patch).filter(key => patch[key] !== undefined);
  if (keys.length === 0) {
    return text;
  }
  const updated = updateControlInFrmText(text, selector, patch);
  if (updated === text) {
    return text;
  }
  return normalizePatchedEqualsSpacing(updated, keys);
}

function buildFormPropertyPatch(
  snapshot: VbeFormDesignerSnapshot,
  currentForm: Record<string, unknown>,
): Record<string, FormPropertyValue | undefined> {
  const patch: Record<string, FormPropertyValue | undefined> = {};
  if (!looseEqual(snapshot.caption, currentForm['caption'] ?? defaultControlValue('caption'))) {
    patch['Caption'] = snapshot.caption;
  }
  if (Number.isFinite(snapshot.widthPt) && snapshot.widthPt > 0) {
    if (!looseEqual(snapshot.widthPt, currentForm['widthPt'] ?? 0)) {
      patch['ClientWidth'] = pointsToTwips(snapshot.widthPt);
    }
  }
  if (Number.isFinite(snapshot.heightPt) && snapshot.heightPt > 0) {
    if (!looseEqual(snapshot.heightPt, currentForm['heightPt'] ?? 0)) {
      patch['ClientHeight'] = pointsToTwips(snapshot.heightPt);
    }
  }
  if (snapshot.backColor !== undefined) {
    const desired = snapshot.backColor >>> 0;
    const current = Number(currentForm['backColor'] ?? 0) >>> 0;
    if (!looseEqual(desired, current)) {
      patch['BackColor'] = formatOleColor(snapshot.backColor);
    }
  }
  if (snapshot.foreColor !== undefined) {
    const desired = snapshot.foreColor >>> 0;
    const current = Number(currentForm['foreColor'] ?? 0) >>> 0;
    if (!looseEqual(desired, current)) {
      patch['ForeColor'] = formatOleColor(snapshot.foreColor);
    }
  }
  return patch;
}

function buildControlPropertyPatch(
  control: VbeFormControlInfo,
  current: Record<string, unknown>,
): Record<string, FormPropertyValue | undefined> {
  const patch: Record<string, FormPropertyValue | undefined> = {};
  const add = (
    key: string,
    desired: unknown,
    frmName: string,
    convert?: (value: unknown) => FormPropertyValue,
  ): void => {
    if (desired === undefined) {
      return;
    }
    const existing = current[key];
    if (looseEqual(desired, existing ?? defaultControlValue(key))) {
      return;
    }
    patch[frmName] = convert ? convert(desired) : desired as FormPropertyValue;
  };
  add('leftPt', control.leftPt, 'Left', value => pointsToTwips(Number(value)));
  add('topPt', control.topPt, 'Top', value => pointsToTwips(Number(value)));
  add('widthPt', control.widthPt, 'Width', value => pointsToTwips(Number(value)));
  add('heightPt', control.heightPt, 'Height', value => pointsToTwips(Number(value)));
  add('caption', control.caption, 'Caption');
  add('text', control.text, 'Text');
  add('value', control.value, 'Value');
  add('visible', control.visible, 'Visible');
  add('enabled', control.enabled, 'Enabled');
  add('tabIndex', control.tabIndex, 'TabIndex', value => Math.round(Number(value)));
  add('backColor', control.backColor, 'BackColor', value => formatOleColor(Number(value)));
  add('foreColor', control.foreColor, 'ForeColor', value => formatOleColor(Number(value)));
  add('fontName', control.fontName, 'FontName');
  add('fontSize', control.fontSize, 'FontSize', value => String(value));
  add('fontBold', control.fontBold, 'FontBold');
  add('fontItalic', control.fontItalic, 'FontItalic');
  return patch;
}

function controlTypeForFrm(control: VbeFormControlInfo): string {
  const candidates = [control.type, control.progId].filter(
    (item): item is string => typeof item === 'string' && item.trim().length > 0,
  );
  for (const candidate of candidates) {
    const raw = candidate.trim();
    const formsProgId = /^Forms\.([^.]+)\.1$/i.exec(raw);
    if (formsProgId) {
      return formsProgId[1]!;
    }
    const msforms = /^(?:MSForms\.)?([A-Za-z_][A-Za-z0-9_]*)$/i.exec(raw);
    if (msforms) {
      return msforms[1]!;
    }
    const resolved = resolveControlType(raw);
    if (!resolved.startsWith('Unknown')) {
      return resolved;
    }
  }
  return control.type || control.progId || 'CommandButton';
}

function normalizeAddedControlBeginLine(text: string, controlName: string): string {
  const escapedName = controlName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const pattern = new RegExp(
    `^(\\s*Begin\\s+)(\\{[0-9A-Fa-f-]+\\}|VB\\.[A-Za-z0-9_]+)(\\s+${escapedName})(\\s*)$`,
    'm',
  );
  return text.replace(pattern, (match, prefix: string, rawType: string, tail: string) => {
    const resolved = resolveControlType(rawType);
    if (resolved.startsWith('Unknown')) {
      return match;
    }
    return `${prefix}VB.${resolved}${tail}`;
  });
}

function patchFormDesignInText(
  text: string,
  componentName: string,
  snapshot: VbeFormDesignerSnapshot,
): string {
  let current = text;
  let design = parseFormDesign(current);
  if (!design.root) {
    const fallbackEol: '\r\n' | '\n' = current.includes('\r\n') ? '\r\n' : '\n';
    const block = renderFormDesignBlock(snapshot, componentName, fallbackEol);
    return current === '' ? block : `${block}${fallbackEol}${current}`;
  }

  const formPatch = buildFormPropertyPatch(snapshot, desiredFormProps(design.root.properties));
  if (Object.keys(formPatch).length > 0) {
    current = applyFormPropertyPatch(current, '__FORM__', formPatch);
    design = parseFormDesign(current);
  }

  const snapshotControls = snapshot.controls ?? [];
  const snapshotByName = new Map(snapshotControls.map(control => [control.name.toLowerCase(), control]));
  // Only compare/remove top-level controls. Nested controls (for example inside a
  // Frame) stay intact unless their parent container itself is removed.
  const topLevel = design.root?.children ?? [];
  for (const existing of topLevel) {
    if (!snapshotByName.has(existing.name.toLowerCase())) {
      current = removeControlFromFrmText(current, existing.name);
    }
  }

  design = parseFormDesign(current);
  const existingByName = new Map((design.root?.children ?? []).map(control => [control.name.toLowerCase(), control]));

  for (const control of snapshotControls) {
    const existing = existingByName.get(control.name.toLowerCase());
    if (!existing) {
      let added = addControlToFrmText(
        current,
        controlTypeForFrm(control),
        control.name,
        {
          left: pointsToTwips(control.leftPt),
          top: pointsToTwips(control.topPt),
          width: pointsToTwips(control.widthPt),
          height: pointsToTwips(control.heightPt),
        },
      );
      if (added === current) {
        continue;
      }
      added = normalizeAddedControlBeginLine(added, control.name);
      current = added;
      design = parseFormDesign(current);
      const addedControl = (design.root?.children ?? []).find(
        item => item.name.toLowerCase() === control.name.toLowerCase(),
      );
      if (addedControl) {
        const patch = buildControlPropertyPatch(control, desiredControlProps(addedControl));
        if (Object.keys(patch).length > 0) {
          current = applyFormPropertyPatch(current, addedControl.name, patch);
          design = parseFormDesign(current);
        }
      }
      existingByName.set(control.name.toLowerCase(), addedControl ?? {
        name: control.name,
        type: control.type,
        rawType: control.type,
        properties: {},
        children: [],
      });
      continue;
    }
    const patch = buildControlPropertyPatch(control, desiredControlProps(existing));
    if (Object.keys(patch).length > 0) {
      current = applyFormPropertyPatch(current, existing.name, patch);
      design = parseFormDesign(current);
    }
  }
  return current;
}

function buildFormFileText(
  existingText: string | undefined,
  componentName: string,
  vbeCode: string,
  snapshot: VbeFormDesignerSnapshot,
): string {
  const base = existingText ?? defaultVbeHeader(componentName, 'form');
  const patched = patchFormDesignInText(base, componentName, snapshot);
  return mergeVbeHeadersAndBody(patched, vbeCode);
}

function canonicalDesignSignature(design: FormDesign): string {
  const part = (control: FormControl): string => {
    const keys = Object.keys(control.properties).sort();
    const props = keys.map(key => `${key}=${control.properties[key] ?? ''}`).join(';');
    return `${control.type}:${control.name}:${props}:[${control.children.map(part).join(',')}]`;
  };
  return design.root ? part(design.root) : '';
}

function localDesignHash(text: string): string {
  try {
    return computeVbeHash(canonicalDesignSignature(parseFormDesign(text)));
  } catch {
    return computeVbeHash('');
  }
}

function vbaBool(value: string | undefined): boolean {
  if (value === undefined) {
    return false;
  }
  const normalized = value.trim().toLowerCase();
  return normalized === 'true' || normalized === '-1' || normalized === '1';
}

function desiredFormProps(props: Record<string, string>): Record<string, unknown> {
  const out: Record<string, unknown> = {};
  if (props['Caption'] !== undefined) {
    out['caption'] = props['Caption'];
  }
  const width = parseNumericProperty(props['ClientWidth'], Number.NaN);
  if (Number.isFinite(width) && width > 0) {
    out['widthPt'] = twipsToPoints(width);
  }
  const height = parseNumericProperty(props['ClientHeight'], Number.NaN);
  if (Number.isFinite(height) && height > 0) {
    out['heightPt'] = twipsToPoints(height);
  }
  const backColor = parseNumericProperty(props['BackColor'], Number.NaN);
  if (Number.isFinite(backColor)) {
    out['backColor'] = backColor >>> 0;
  }
  const foreColor = parseNumericProperty(props['ForeColor'], Number.NaN);
  if (Number.isFinite(foreColor)) {
    out['foreColor'] = foreColor >>> 0;
  }
  return out;
}

function desiredControlProps(control: FormControl): Record<string, unknown> {
  const props = control.properties;
  const out: Record<string, unknown> = {};
  const numProp = (key: string): number | undefined => {
    if (props[key] === undefined) {
      return undefined;
    }
    const parsed = parseNumericProperty(props[key], Number.NaN);
    return Number.isFinite(parsed) ? parsed : undefined;
  };
  const left = numProp('Left');
  if (left !== undefined) { out['leftPt'] = twipsToPoints(left); }
  const top = numProp('Top');
  if (top !== undefined) { out['topPt'] = twipsToPoints(top); }
  const width = numProp('Width');
  if (width !== undefined) { out['widthPt'] = twipsToPoints(width); }
  const height = numProp('Height');
  if (height !== undefined) { out['heightPt'] = twipsToPoints(height); }
  if (props['Caption'] !== undefined) { out['caption'] = props['Caption']; }
  if (props['Text'] !== undefined) { out['text'] = props['Text']; }
  if (props['Value'] !== undefined) { out['value'] = props['Value']; }
  if (props['Visible'] !== undefined) { out['visible'] = vbaBool(props['Visible']); }
  if (props['Enabled'] !== undefined) { out['enabled'] = vbaBool(props['Enabled']); }
  const tabIndex = numProp('TabIndex');
  if (tabIndex !== undefined) { out['tabIndex'] = Math.round(tabIndex); }
  const backColor = numProp('BackColor');
  if (backColor !== undefined) { out['backColor'] = backColor >>> 0; }
  const foreColor = numProp('ForeColor');
  if (foreColor !== undefined) { out['foreColor'] = foreColor >>> 0; }
  const fontName = props['Font.Name'] ?? props['FontName'];
  if (fontName !== undefined) { out['fontName'] = fontName; }
  const fontSizeRaw = props['Font.Size'] ?? props['FontSize'];
  if (fontSizeRaw !== undefined) {
    const size = parseNumericProperty(fontSizeRaw, Number.NaN);
    if (Number.isFinite(size)) { out['fontSize'] = round2(size); }
  }
  if (props['Font.Weight'] !== undefined) {
    out['fontBold'] = parseNumericProperty(props['Font.Weight'], 400) >= 700;
  } else if (props['FontBold'] !== undefined) {
    out['fontBold'] = vbaBool(props['FontBold']);
  }
  const fontItalic = props['Font.Italic'] ?? props['FontItalic'];
  if (fontItalic !== undefined) { out['fontItalic'] = vbaBool(fontItalic); }
  return out;
}

function defaultControlValue(key: string): unknown {
  switch (key) {
    case 'visible':
    case 'enabled':
      return true;
    case 'tabIndex':
    case 'leftPt':
    case 'topPt':
    case 'widthPt':
    case 'heightPt':
    case 'backColor':
    case 'foreColor':
      return 0;
    case 'fontBold':
    case 'fontItalic':
      return false;
    default:
      return '';
  }
}

function looseEqual(a: unknown, b: unknown): boolean {
  if (typeof a === 'number' && typeof b === 'number') {
    return Math.abs(a - b) < 0.06;
  }
  if (typeof a === 'boolean' && typeof b === 'boolean') {
    return a === b;
  }
  if (a === b) {
    return true;
  }
  return String(a) === String(b ?? '');
}

function designMatchesSnapshot(design: FormDesign, snapshot: VbeFormDesignerSnapshot): boolean {
  const root = design.root;
  if (!root) {
    return snapshot.controls.length === 0;
  }
  const formProps = desiredFormProps(root.properties);
  if (formProps['caption'] !== undefined && formProps['caption'] !== snapshot.caption) {
    return false;
  }
  for (const key of ['widthPt', 'heightPt', 'backColor', 'foreColor'] as const) {
    const desired = formProps[key];
    if (desired === undefined) {
      continue;
    }
    const current = (snapshot as unknown as Record<string, unknown>)[key];
    if (!looseEqual(desired, current ?? defaultControlValue(key))) {
      return false;
    }
  }
  if (root.children.length !== snapshot.controls.length) {
    return false;
  }
  const byName = new Map(snapshot.controls.map(control => [control.name.toLowerCase(), control]));
  for (const control of root.children) {
    const existing = byName.get(control.name.toLowerCase());
    if (!existing) {
      return false;
    }
    const desired = desiredControlProps(control);
    for (const [key, value] of Object.entries(desired)) {
      const current = (existing as unknown as Record<string, unknown>)[key];
      if (!looseEqual(value, current ?? defaultControlValue(key))) {
        return false;
      }
    }
  }
  return true;
}

/* -------------------------------------------------------------------------- */
/* VbeSyncManager                                                             */
/* -------------------------------------------------------------------------- */

export interface VbeSyncManagerOptions {
  mode?: VbeSyncMode;
  debounceMs?: number;
  /** One or more workspace roots scanned by pullAll/pushAll. */
  projectRoot?: string;
  projectRoots?: string[];
  host?: VbeSyncHost;
  /** Synchronize .frm design blocks with the VBE Form Designer. Default true. */
  syncDesigner?: boolean;
  onError?: (error: unknown) => void;
}

export interface VbeSyncFileResult {
  action: 'pulled' | 'pushed' | 'inSync' | 'conflict' | 'skipped';
  project?: string;
  component?: string;
  localUri?: string;
  codeHash?: string;
  conflict?: VbeSyncConflict;
  reason?: string;
}

export interface VbeSyncSummary {
  pulled: number;
  pushed: number;
  skipped: number;
  conflicts: number;
  conflictItems: VbeSyncConflict[];
}

export interface VbePullOptions {
  /** Overwrite un-synced local edits instead of recording a conflict. */
  force?: boolean;
}

export interface VbePushOptions {
  /** Overwrite un-synced VBE edits instead of recording a conflict. */
  force?: boolean;
}

export type VbeConflictWinner = 'local' | 'vbe';

const DEFAULT_DEBOUNCE_MS = 400;

export class VbeSyncManager {
  private readonly mappings = new Map<string, VbeSyncMapping>();
  private readonly conflicts = new Map<string, VbeSyncConflict>();
  private readonly designerState = new Map<string, { localHash: string; vbeHash: string }>();
  private readonly pendingTimers = new Map<string, ReturnType<typeof setTimeout>>();
  private changeChain: Promise<void> = Promise.resolve();
  private readonly host: VbeSyncHost;
  private readonly changesSubscription: { dispose(): void };
  private readonly renameSubscription: { dispose(): void };
  private readonly debounceMs: number;
  private readonly syncDesigner: boolean;
  private readonly onError?: (error: unknown) => void;
  private projectRoots: string[];
  private currentMode: VbeSyncMode;
  private disposed = false;

  constructor(private readonly manager: VbeManager, options: VbeSyncManagerOptions = {}) {
    this.currentMode = options.mode ?? 'realtime';
    this.debounceMs = options.debounceMs ?? DEFAULT_DEBOUNCE_MS;
    this.host = options.host ?? new DefaultVbeSyncHost();
    this.syncDesigner = options.syncDesigner ?? true;
    this.onError = options.onError;
    this.projectRoots = [
      ...(options.projectRoots ?? []),
      ...(options.projectRoot ? [options.projectRoot] : []),
    ];
    this.changesSubscription = this.manager.onDidReceiveChanges(payload => {
      this.handleVbeChanges(payload.changes);
    });
    this.renameSubscription = this.manager.onDidRenameComponent(event => {
      this.handleComponentRenamed(event);
    });
  }

  get mode(): VbeSyncMode {
    return this.currentMode;
  }

  setMode(mode: VbeSyncMode): void {
    this.currentMode = mode;
    if (mode === 'manual') {
      this.clearPendingTimers();
    }
  }

  setProjectRoots(roots: string[]): void {
    this.projectRoots = [...roots];
  }

  getMappings(): VbeSyncMapping[] {
    return [...this.mappings.values()].map(mapping => ({ ...mapping }));
  }

  getConflicts(): VbeSyncConflict[] {
    return [...this.conflicts.values()].map(conflict => ({ ...conflict }));
  }

  getMapping(project: string, component: string): VbeSyncMapping | undefined {
    const mapping = this.mappings.get(mappingKey(project, component));
    return mapping ? { ...mapping } : undefined;
  }

  /**
   * Called by the editor integration for local document changes / saves.
   * realtime: debounce (default 400 ms) then two-way sync.
   * onSave:   only save events trigger an immediate sync.
   * manual:   ignored (use syncFile / pullAll / pushAll explicitly).
   */
  notifyLocalChange(localUri: string, kind: 'change' | 'save' = 'change'): void {
    if (this.disposed) {
      return;
    }
    const uri = normalizeLocalUri(localUri);
    if (this.currentMode === 'manual') {
      return;
    }
    if (this.currentMode === 'onSave') {
      if (kind !== 'save') {
        return;
      }
      void this.syncFile(uri).catch(error => this.reportError(error));
      return;
    }
    if (this.currentMode === 'realtime') {
      const existing = this.pendingTimers.get(uri);
      if (existing) {
        clearTimeout(existing);
      }
      const timer = setTimeout(() => {
        this.pendingTimers.delete(uri);
        void this.syncFile(uri).catch(error => this.reportError(error));
      }, this.debounceMs);
      timer.unref?.();
      this.pendingTimers.set(uri, timer);
    }
  }

  /**
   * Two-way reconciliation for one local .bas/.cls/.frm file.
   */
  async syncFile(localUri: string): Promise<VbeSyncFileResult> {
    this.assertConnected();
    const uri = normalizeLocalUri(localUri);
    const localText = await this.host.readText(uri);
    if (localText === undefined) {
      return { action: 'skipped', localUri: uri, reason: 'local-file-missing' };
    }
    const target = this.resolveComponentForLocalUri(uri);
    if (!target) {
      return { action: 'skipped', localUri: uri, reason: 'component-not-found' };
    }
    const project = target.project;
    const component = target.component;
    const key = mappingKey(project.name, component.name);
    const mapping = this.mappings.get(key) ?? this.findMappingByLocalUri(uri);

    const localBody = stripVbeHeaders(localText);
    const localHash = computeVbeHash(localBody);
    const codeResult = await this.manager.getComponentCode(project.name, component.name);
    const vbeCode = codeResult.code;
    const vbeHash = computeVbeHash(vbeCode);

    let codeAction: 'pushed' | 'pulled' | 'inSync' | 'conflict';
    if (!mapping) {
      codeAction = localHash === vbeHash ? 'inSync' : 'conflict';
    } else {
      const localChanged = localHash !== mapping.lastSyncedHash;
      const vbeChanged = vbeHash !== mapping.lastSyncedHash;
      if (!localChanged && !vbeChanged) {
        codeAction = 'inSync';
      } else if (localChanged && vbeChanged) {
        codeAction = localHash === vbeHash ? 'inSync' : 'conflict';
      } else {
        codeAction = localChanged ? 'pushed' : 'pulled';
      }
    }

    if (codeAction === 'conflict') {
      const conflict: VbeSyncConflict = {
        project: project.name,
        component: component.name,
        localUri: uri,
        vbeCode,
        localCode: localText,
        detectedAt: Date.now(),
      };
      this.recordConflict(key, conflict);
      return {
        action: 'conflict',
        project: project.name,
        component: component.name,
        localUri: uri,
        conflict,
      };
    }

    if (codeAction === 'pushed') {
      await this.manager.setComponentCode(project.name, component.name, localBody);
      const now = Date.now();
      const updated: VbeSyncMapping = {
        project: project.name,
        component: component.name,
        kind: component.kind,
        localUri: uri,
        vbeUri: buildVbeUri(project.name, component.name, component.kind),
        lastSyncedHash: localHash,
        lastDirection: 'localToVbe',
        syncedAt: now,
      };
      this.storeMapping(key, updated, mapping);
      this.conflicts.delete(key);
      if (component.kind === 'form' && this.syncDesigner) {
        await this.pushDesignerIfChanged(project, component, localText, key, true);
      }
      return {
        action: 'pushed',
        project: project.name,
        component: component.name,
        localUri: uri,
        codeHash: localHash,
      };
    }

    if (codeAction === 'pulled') {
      const prepared = await this.buildLocalContentForVbe(project, component, localText, vbeCode);
      await this.host.writeText(uri, prepared.text);
      const now = Date.now();
      const updated: VbeSyncMapping = {
        project: project.name,
        component: component.name,
        kind: component.kind,
        localUri: uri,
        vbeUri: buildVbeUri(project.name, component.name, component.kind),
        lastSyncedHash: vbeHash,
        lastDirection: 'vbeToLocal',
        syncedAt: now,
      };
      this.storeMapping(key, updated, mapping);
      this.conflicts.delete(key);
      if (prepared.snapshot) {
        this.designerState.set(key, {
          localHash: localDesignHash(prepared.text),
          vbeHash: prepared.snapshot.designerHash,
        });
      }
      return {
        action: 'pulled',
        project: project.name,
        component: component.name,
        localUri: uri,
        codeHash: vbeHash,
      };
    }

    // codeAction === 'inSync': make sure the mapping exists, then reconcile .frm designer.
    const now = Date.now();
    const syncedMapping: VbeSyncMapping = {
      project: project.name,
      component: component.name,
      kind: component.kind,
      localUri: uri,
      vbeUri: buildVbeUri(project.name, component.name, component.kind),
      lastSyncedHash: vbeHash,
      lastDirection: mapping?.lastDirection ?? 'initial',
      syncedAt: mapping ? mapping.syncedAt : now,
    };
    this.storeMapping(key, syncedMapping, mapping);
    this.conflicts.delete(key);

    if (component.kind === 'form' && this.syncDesigner) {
      const designResult = await this.reconcileDesignerForSync(project, component, uri, localText, vbeCode, syncedMapping, key);
      if (designResult) {
        return designResult;
      }
    }
    return {
      action: 'inSync',
      project: project.name,
      component: component.name,
      localUri: uri,
      codeHash: vbeHash,
    };
  }

  /**
   * Pull all VBE components into local workspace files (header and design block preserved).
   */
  async pullAll(projectFilter?: string, options: VbePullOptions = {}): Promise<VbeSyncSummary> {
    this.assertConnected();
    const projects = await this.manager.refreshProjects();
    const filtered = projectFilter
      ? projects.filter(project => project.name.toLowerCase() === projectFilter.toLowerCase())
      : projects;
    if (projectFilter && filtered.length === 0) {
      throw new Error(`找不到 VBE 工程：${projectFilter}`);
    }
    const summary: VbeSyncSummary = { pulled: 0, pushed: 0, skipped: 0, conflicts: 0, conflictItems: [] };
    const workspaceFiles = await this.scanWorkspaceFiles();

    for (const project of filtered) {
      for (const component of project.components) {
        const key = mappingKey(project.name, component.name);
        const mapping = this.mappings.get(key);
        let localUri: string | undefined;
        if (mapping?.localUri) {
          localUri = normalizeLocalUri(mapping.localUri);
        } else {
          const extension = kindToExtension(component.kind);
          const matches = workspaceFiles.filter(file =>
            file.name.toLowerCase() === component.name.toLowerCase() && file.extension === extension);
          if (matches.length > 0) {
            const preferred = matches.find(file =>
              file.path.toLowerCase().includes(`${path.sep}${project.name.toLowerCase()}${path.sep}`)) ?? matches[0]!;
            localUri = preferred.uri;
          } else if (this.projectRoots[0]) {
            localUri = normalizeLocalUri(pathToFileURL(path.join(path.resolve(this.projectRoots[0]), `${component.name}${extension}`)).href);
          }
        }
        if (!localUri) {
          summary.skipped++;
          continue;
        }

        let vbeCode: string;
        try {
          const codeResult = await this.manager.getComponentCode(project.name, component.name);
          vbeCode = codeResult.code;
        } catch (error) {
          this.reportError(error);
          summary.skipped++;
          continue;
        }
        const vbeHash = computeVbeHash(vbeCode);
        const existingText = await this.host.readText(localUri);
        const existingHash = existingText !== undefined ? computeVbeHash(stripVbeHeaders(existingText)) : undefined;

        if (existingText !== undefined && existingHash !== vbeHash && !options.force) {
          const localUnchanged = mapping !== undefined && existingHash === mapping.lastSyncedHash;
          if (!localUnchanged) {
            const conflict: VbeSyncConflict = {
              project: project.name,
              component: component.name,
              localUri,
              vbeCode,
              localCode: existingText,
              detectedAt: Date.now(),
            };
            this.recordConflict(key, conflict);
            summary.conflicts++;
            summary.conflictItems.push(conflict);
            continue;
          }
        }

        let prepared: { text: string; snapshot?: VbeFormDesignerSnapshot } | undefined;
        if (existingText !== undefined && existingHash === vbeHash) {
          let snapshot: VbeFormDesignerSnapshot | undefined;
          let designerUnchanged = true;
          if (component.kind === 'form' && this.syncDesigner) {
            snapshot = await this.getDesignerSnapshotQuiet(project.name, component.name);
            if (snapshot) {
              const parsed = parseFormDesign(existingText);
              designerUnchanged = parsed.root !== undefined && designMatchesSnapshot(parsed, snapshot);
            }
          }
          if (designerUnchanged) {
            // Code body and designer are already current: keep the local file untouched.
            prepared = { text: existingText, snapshot };
          }
        }
        if (!prepared) {
          prepared = await this.buildLocalContentForVbe(project, component, existingText, vbeCode);
          try {
            await this.host.writeText(localUri, prepared.text);
          } catch (error) {
            this.reportError(error);
            summary.skipped++;
            continue;
          }
        }
        const updated: VbeSyncMapping = {
          project: project.name,
          component: component.name,
          kind: component.kind,
          localUri,
          vbeUri: buildVbeUri(project.name, component.name, component.kind),
          lastSyncedHash: vbeHash,
          lastDirection: 'vbeToLocal',
          syncedAt: Date.now(),
        };
        this.storeMapping(key, updated, mapping);
        this.conflicts.delete(key);
        if (prepared.snapshot) {
          this.designerState.set(key, {
            localHash: localDesignHash(prepared.text),
            vbeHash: prepared.snapshot.designerHash,
          });
        }
        summary.pulled++;
      }
    }
    return summary;
  }

  /**
   * Push local workspace .bas/.cls/.frm files into VBE components.
   */
  async pushAll(projectFilter?: string, options: VbePushOptions = {}): Promise<VbeSyncSummary> {
    this.assertConnected();
    const projects = await this.manager.refreshProjects();
    const filtered = projectFilter
      ? projects.filter(project => project.name.toLowerCase() === projectFilter.toLowerCase())
      : projects;
    if (projectFilter && filtered.length === 0) {
      throw new Error(`找不到 VBE 工程：${projectFilter}`);
    }
    const summary: VbeSyncSummary = { pulled: 0, pushed: 0, skipped: 0, conflicts: 0, conflictItems: [] };
    const workspaceFiles = await this.scanWorkspaceFiles();

    interface PushTarget {
      localUri: string;
      text: string;
      project: VbeProjectInfo;
      componentName: string;
      kind: VbeComponentKind;
      component?: VbeComponentInfo;
    }
    const targets: PushTarget[] = [];

    if (workspaceFiles.length > 0) {
      for (const file of workspaceFiles) {
        const existingMapping = this.findMappingByLocalUri(file.uri);
        let project: VbeProjectInfo | undefined;
        let componentName = file.name;
        if (existingMapping) {
          project = filtered.find(item => item.name.toLowerCase() === existingMapping.project.toLowerCase());
          if (!project) {
            continue;
          }
          const mapped = project.components.find(item => item.name.toLowerCase() === existingMapping.component.toLowerCase());
          componentName = mapped?.name ?? existingMapping.component;
        } else if (filtered.length === 1) {
          project = filtered[0];
        } else {
          const matching = filtered.filter(item =>
            item.components.some(component => component.name.toLowerCase() === file.name.toLowerCase()));
          if (matching.length === 1) {
            project = matching[0];
          } else {
            const lowerPath = file.path.toLowerCase();
            const byPath = filtered.filter(item =>
              lowerPath.includes(`${path.sep}${item.name.toLowerCase()}${path.sep}`));
            if (byPath.length === 1) {
              project = byPath[0];
            }
          }
        }
        if (!project) {
          summary.skipped++;
          continue;
        }
        const text = await this.host.readText(file.uri);
        if (text === undefined) {
          summary.skipped++;
          continue;
        }
        const existingComponent = project.components.find(item =>
          item.name.toLowerCase() === componentName.toLowerCase());
        targets.push({
          localUri: file.uri,
          text,
          project,
          componentName: existingComponent?.name ?? componentName,
          kind: existingComponent?.kind ?? file.kind,
          component: existingComponent,
        });
      }
    } else {
      for (const mapping of this.mappings.values()) {
        if (!mapping.localUri) {
          continue;
        }
        const project = filtered.find(item => item.name.toLowerCase() === mapping.project.toLowerCase());
        if (!project) {
          continue;
        }
        const component = project.components.find(item =>
          item.name.toLowerCase() === mapping.component.toLowerCase());
        if (!component) {
          continue;
        }
        const text = await this.host.readText(normalizeLocalUri(mapping.localUri));
        if (text === undefined) {
          summary.skipped++;
          continue;
        }
        targets.push({
          localUri: normalizeLocalUri(mapping.localUri),
          text,
          project,
          componentName: component.name,
          kind: component.kind,
          component,
        });
      }
    }

    for (const target of targets) {
      const { project, componentName, kind, localUri, text } = target;
      const key = mappingKey(project.name, componentName);
      const existingMapping = this.mappings.get(key) ?? this.findMappingByLocalUri(localUri);
      const body = stripVbeHeaders(text);
      const localHash = computeVbeHash(body);
      let component = target.component;

      if (!component) {
        if (kind === 'document') {
          summary.skipped++;
          continue;
        }
        try {
          component = await this.manager.addComponent(project.name, kind, componentName);
        } catch (error) {
          this.reportError(error);
          summary.skipped++;
          continue;
        }
      } else {
        let vbeCode: string;
        try {
          const codeResult = await this.manager.getComponentCode(project.name, component.name);
          vbeCode = codeResult.code;
        } catch (error) {
          this.reportError(error);
          summary.skipped++;
          continue;
        }
        const vbeHash = computeVbeHash(vbeCode);
        if (vbeHash === localHash) {
          const mapping: VbeSyncMapping = {
            project: project.name,
            component: component.name,
            kind: component.kind,
            localUri,
            vbeUri: buildVbeUri(project.name, component.name, component.kind),
            lastSyncedHash: vbeHash,
            lastDirection: existingMapping?.lastDirection ?? 'initial',
            syncedAt: existingMapping?.syncedAt ?? Date.now(),
          };
          this.storeMapping(key, mapping, existingMapping);
          this.conflicts.delete(key);
          let designPushed = false;
          if (component.kind === 'form' && this.syncDesigner) {
            try {
              const snapshot = await this.getDesignerSnapshotQuiet(project.name, component.name);
              if (snapshot) {
                if (!designMatchesSnapshot(parseFormDesign(text), snapshot)) {
                  const updatedSnapshot = await this.applyLocalDesignToVbe(project.name, component.name, text, snapshot);
                  if (updatedSnapshot) {
                    this.designerState.set(key, {
                      localHash: localDesignHash(text),
                      vbeHash: updatedSnapshot.designerHash,
                    });
                    designPushed = updatedSnapshot.designerHash !== snapshot.designerHash;
                  }
                } else {
                  this.designerState.set(key, {
                    localHash: localDesignHash(text),
                    vbeHash: snapshot.designerHash,
                  });
                }
              }
            } catch (error) {
              this.reportError(error);
            }
          }
          if (designPushed) {
            summary.pushed++;
          } else {
            summary.skipped++;
          }
          continue;
        }
        if (existingMapping) {
          if (localHash === existingMapping.lastSyncedHash) {
            // Local unchanged; pushing would overwrite newer VBE edits.
            summary.skipped++;
            continue;
          }
          if (vbeHash !== existingMapping.lastSyncedHash && !options.force) {
            const conflict: VbeSyncConflict = {
              project: project.name,
              component: component.name,
              localUri,
              vbeCode,
              localCode: text,
              detectedAt: Date.now(),
            };
            this.recordConflict(key, conflict);
            summary.conflicts++;
            summary.conflictItems.push(conflict);
            continue;
          }
        } else if (!options.force) {
          const conflict: VbeSyncConflict = {
            project: project.name,
            component: component.name,
            localUri,
            vbeCode,
            localCode: text,
            detectedAt: Date.now(),
          };
          this.recordConflict(key, conflict);
          summary.conflicts++;
          summary.conflictItems.push(conflict);
          continue;
        }
      }

      try {
        await this.manager.setComponentCode(project.name, component.name, body);
        const updated: VbeSyncMapping = {
          project: project.name,
          component: component.name,
          kind: component.kind,
          localUri,
          vbeUri: buildVbeUri(project.name, component.name, component.kind),
          lastSyncedHash: localHash,
          lastDirection: 'localToVbe',
          syncedAt: Date.now(),
        };
        this.storeMapping(key, updated, existingMapping);
        this.conflicts.delete(key);
        if (component.kind === 'form' && this.syncDesigner) {
          try {
            const snapshot = await this.applyLocalDesignToVbe(project.name, component.name, text);
            if (snapshot) {
              this.designerState.set(key, {
                localHash: localDesignHash(text),
                vbeHash: snapshot.designerHash,
              });
            }
          } catch (error) {
            this.reportError(error);
          }
        }
        summary.pushed++;
      } catch (error) {
        this.reportError(error);
        summary.skipped++;
      }
    }
    return summary;
  }

  /**
   * Resolve a recorded conflict by choosing the local file or the VBE component.
   */
  async resolveConflict(project: string, component: string, winner: VbeConflictWinner): Promise<void> {
    this.assertConnected();
    const key = mappingKey(project, component);
    const conflict = this.conflicts.get(key);
    if (!conflict) {
      throw new Error(`没有找到冲突：${project}.${component}`);
    }
    const mapping = this.mappings.get(key);
    const localUri = normalizeLocalUri(conflict.localUri);
    const info = this.findComponentInfo(project, component);
    const actualProject = info?.project.name ?? mapping?.project ?? project;
    const actualComponent = info?.component.name ?? mapping?.component ?? component;
    const kind = mapping?.kind ?? info?.component.kind ?? 'standard';
    let localText = await this.host.readText(localUri);
    if (localText === undefined) {
      localText = conflict.localCode;
    }

    if (winner === 'local') {
      const body = stripVbeHeaders(localText);
      const localHash = computeVbeHash(body);
      await this.manager.setComponentCode(actualProject, actualComponent, body);
      const updated: VbeSyncMapping = {
        project: actualProject,
        component: actualComponent,
        kind,
        localUri,
        vbeUri: buildVbeUri(actualProject, actualComponent, kind),
        lastSyncedHash: localHash,
        lastDirection: 'localToVbe',
        syncedAt: Date.now(),
      };
      this.storeMapping(key, updated, mapping);
      if (kind === 'form' && this.syncDesigner) {
        try {
          const snapshot = await this.applyLocalDesignToVbe(actualProject, actualComponent, localText);
          if (snapshot) {
            this.designerState.set(key, {
              localHash: localDesignHash(localText),
              vbeHash: snapshot.designerHash,
            });
          }
        } catch (error) {
          this.reportError(error);
        }
      }
    } else {
      const codeResult = await this.manager.getComponentCode(actualProject, actualComponent);
      const vbeCode = codeResult.code;
      const vbeHash = computeVbeHash(vbeCode);
      const componentInfo = info?.component ?? {
        name: actualComponent,
        kind,
        vbeType: kind === 'class' ? 2 : kind === 'form' ? 3 : kind === 'document' ? 100 : 1,
        lineCount: 0,
      } as VbeComponentInfo;
      const projectInfo = info?.project ?? {
        name: actualProject,
        fileName: '',
        protection: 0,
        components: [componentInfo],
        references: [],
      } as VbeProjectInfo;
      const prepared = await this.buildLocalContentForVbe(projectInfo, componentInfo, localText, vbeCode);
      await this.host.writeText(localUri, prepared.text);
      const updated: VbeSyncMapping = {
        project: actualProject,
        component: actualComponent,
        kind: componentInfo.kind,
        localUri,
        vbeUri: buildVbeUri(actualProject, actualComponent, componentInfo.kind),
        lastSyncedHash: vbeHash,
        lastDirection: 'vbeToLocal',
        syncedAt: Date.now(),
      };
      this.storeMapping(key, updated, mapping);
      if (prepared.snapshot) {
        this.designerState.set(key, {
          localHash: localDesignHash(prepared.text),
          vbeHash: prepared.snapshot.designerHash,
        });
      }
    }
    this.conflicts.delete(key);
  }

  /** Wait until all asynchronous VBE change handlers queued so far have finished. */
  async whenIdle(): Promise<void> {
    await this.changeChain;
  }

  dispose(): void {
    if (this.disposed) {
      return;
    }
    this.disposed = true;
    this.clearPendingTimers();
    this.changesSubscription.dispose();
    this.renameSubscription.dispose();
  }

  /* ------------------------------ internals ------------------------------ */

  private assertConnected(): void {
    if (this.disposed) {
      throw new Error('VBE 同步管理器已关闭。');
    }
    if (!this.manager.connected) {
      throw new Error('VBE 尚未连接，请先连接 Excel。');
    }
  }

  private reportError(error: unknown): void {
    try {
      this.onError?.(error);
    } catch {
      // ignore
    }
  }

  private clearPendingTimers(): void {
    for (const timer of this.pendingTimers.values()) {
      clearTimeout(timer);
    }
    this.pendingTimers.clear();
  }

  private storeMapping(key: string, mapping: VbeSyncMapping, previous?: VbeSyncMapping): void {
    // If the mapping was previously found by local URI under another key (renamed component), drop it.
    if (previous) {
      for (const [existingKey, existing] of [...this.mappings.entries()]) {
        if (existing === previous && existingKey !== key) {
          this.mappings.delete(existingKey);
        }
      }
    }
    this.mappings.set(key, mapping);
  }

  private recordConflict(key: string, conflict: VbeSyncConflict): void {
    this.conflicts.set(key, conflict);
  }

  private findMappingByLocalUri(localUri: string): VbeSyncMapping | undefined {
    const normalized = normalizeLocalUri(localUri);
    for (const mapping of this.mappings.values()) {
      if (mapping.localUri && normalizeLocalUri(mapping.localUri) === normalized) {
        return mapping;
      }
    }
    return undefined;
  }

  private findComponentInfo(project: string, component: string): { project: VbeProjectInfo; component: VbeComponentInfo } | undefined {
    const projectInfo = this.manager.projects.find(item => item.name.toLowerCase() === project.toLowerCase());
    if (!projectInfo) {
      return undefined;
    }
    const componentInfo = projectInfo.components.find(item => item.name.toLowerCase() === component.toLowerCase());
    if (!componentInfo) {
      return undefined;
    }
    return { project: projectInfo, component: componentInfo };
  }

  private resolveComponentForLocalUri(localUri: string): { project: VbeProjectInfo; component: VbeComponentInfo } | undefined {
    const mapping = this.findMappingByLocalUri(localUri);
    if (mapping) {
      const found = this.findComponentInfo(mapping.project, mapping.component);
      if (found) {
        return found;
      }
    }
    let filePath: string;
    try {
      filePath = fileURLToPath(localUri);
    } catch {
      return undefined;
    }
    const extension = path.extname(filePath).toLowerCase();
    const baseName = path.basename(filePath, path.extname(filePath));
    const matches: Array<{ project: VbeProjectInfo; component: VbeComponentInfo }> = [];
    for (const project of this.manager.projects) {
      const component = project.components.find(item =>
        item.name.toLowerCase() === baseName.toLowerCase() && kindToExtension(item.kind) === extension);
      if (component) {
        matches.push({ project, component });
      }
    }
    if (matches.length === 1) {
      return matches[0];
    }
    if (matches.length > 1) {
      const lowerPath = filePath.toLowerCase();
      const byPath = matches.filter(match =>
        lowerPath.includes(`${path.sep}${match.project.name.toLowerCase()}${path.sep}`));
      if (byPath.length === 1) {
        return byPath[0];
      }
    }
    return undefined;
  }

  private async scanWorkspaceFiles(): Promise<ScannedLocalFile[]> {
    const results: ScannedLocalFile[] = [];
    const seen = new Set<string>();
    for (const root of this.projectRoots) {
      for (const file of await scanVbeFiles(root)) {
        if (!seen.has(file.uri)) {
          seen.add(file.uri);
          results.push(file);
        }
      }
    }
    return results;
  }

  private async getDesignerSnapshotQuiet(project: string, component: string): Promise<VbeFormDesignerSnapshot | undefined> {
    try {
      return await this.manager.getFormDesigner(project, component);
    } catch {
      return undefined;
    }
  }

  private async buildLocalContentForVbe(
    project: VbeProjectInfo,
    component: VbeComponentInfo,
    existingText: string | undefined,
    vbeCode: string,
  ): Promise<{ text: string; snapshot?: VbeFormDesignerSnapshot }> {
    let snapshot: VbeFormDesignerSnapshot | undefined;
    if (component.kind === 'form' && this.syncDesigner) {
      snapshot = await this.getDesignerSnapshotQuiet(project.name, component.name);
    }
    if (snapshot) {
      return {
        text: buildFormFileText(existingText, component.name, vbeCode, snapshot),
        snapshot,
      };
    }
    const base = existingText ?? defaultVbeHeader(component.name, component.kind);
    return { text: mergeVbeHeadersAndBody(base, vbeCode) };
  }

  /**
   * Apply local .frm design block changes into the VBE Form Designer and return the
   * freshest designer snapshot (or undefined when the designer is unavailable).
   */
  private async applyLocalDesignToVbe(
    projectName: string,
    componentName: string,
    localText: string,
    currentSnapshot?: VbeFormDesignerSnapshot,
  ): Promise<VbeFormDesignerSnapshot | undefined> {
    let snapshot = currentSnapshot ?? await this.getDesignerSnapshotQuiet(projectName, componentName);
    if (!snapshot) {
      return undefined;
    }
    const design = parseFormDesign(localText);
    const root = design.root;
    if (!root) {
      return snapshot;
    }
    let mutated = false;

    const formProps = desiredFormProps(root.properties);
    const changedFormProps: Record<string, unknown> = {};
    if (formProps['caption'] !== undefined && formProps['caption'] !== snapshot.caption) {
      changedFormProps['caption'] = formProps['caption'];
    }
    for (const key of ['widthPt', 'heightPt', 'backColor', 'foreColor'] as const) {
      const desired = formProps[key];
      if (desired === undefined) {
        continue;
      }
      const current = (snapshot as unknown as Record<string, unknown>)[key];
      if (!looseEqual(desired, current ?? defaultControlValue(key))) {
        changedFormProps[key] = desired;
      }
    }
    if (Object.keys(changedFormProps).length > 0) {
      snapshot = await this.manager.setFormControl(projectName, componentName, '__FORM__', changedFormProps);
      mutated = true;
    }

    const localControls = root.children;
    const localNames = new Set(localControls.map(control => control.name.toLowerCase()));
    const snapshotByName = new Map(snapshot.controls.map(control => [control.name.toLowerCase(), control]));

    for (const control of localControls) {
      const desired = desiredControlProps(control);
      const existing = snapshotByName.get(control.name.toLowerCase());
      if (!existing) {
        const bounds = {
          left: typeof desired['leftPt'] === 'number' ? desired['leftPt'] : 0,
          top: typeof desired['topPt'] === 'number' ? desired['topPt'] : 0,
          width: typeof desired['widthPt'] === 'number' ? desired['widthPt'] : 0,
          height: typeof desired['heightPt'] === 'number' ? desired['heightPt'] : 0,
        };
        let controlType = control.type;
        if (!controlType || controlType.startsWith('Unknown')) {
          controlType = control.rawType;
        }
        if (controlType.startsWith('{')) {
          controlType = 'CommandButton';
        }
        snapshot = await this.manager.addFormControl(projectName, componentName, controlType, control.name, bounds);
        mutated = true;
        const extra: Record<string, unknown> = {};
        for (const key of ['caption', 'text', 'value', 'visible', 'enabled', 'tabIndex', 'backColor', 'foreColor', 'fontName', 'fontSize', 'fontBold', 'fontItalic']) {
          if (desired[key] !== undefined) {
            extra[key] = desired[key];
          }
        }
        if (Object.keys(extra).length > 0) {
          snapshot = await this.manager.setFormControl(projectName, componentName, control.name, extra);
        }
      } else {
        const changes: Record<string, unknown> = {};
        for (const [key, value] of Object.entries(desired)) {
          const current = (existing as unknown as Record<string, unknown>)[key];
          if (!looseEqual(value, current ?? defaultControlValue(key))) {
            changes[key] = value;
          }
        }
        if (Object.keys(changes).length > 0) {
          snapshot = await this.manager.setFormControl(projectName, componentName, existing.name, changes);
          mutated = true;
        }
      }
    }

    const toRemove = snapshot.controls
      .filter(control => !localNames.has(control.name.toLowerCase()))
      .map(control => control.name);
    for (const controlName of toRemove) {
      snapshot = await this.manager.removeFormControl(projectName, componentName, controlName);
      mutated = true;
    }

    if (mutated) {
      const fresh = await this.getDesignerSnapshotQuiet(projectName, componentName);
      return fresh ?? snapshot;
    }
    return snapshot;
  }

  /**
   * After a code push / explicit sync: push local design changes to VBE when needed.
   */
  private async pushDesignerIfChanged(
    project: VbeProjectInfo,
    component: VbeComponentInfo,
    localText: string,
    key: string,
    forcePush: boolean,
  ): Promise<string | undefined> {
    try {
      const snapshot = await this.getDesignerSnapshotQuiet(project.name, component.name);
      if (!snapshot) {
        return undefined;
      }
      const localHash = localDesignHash(localText);
      if (!forcePush && designMatchesSnapshot(parseFormDesign(localText), snapshot)) {
        this.designerState.set(key, { localHash, vbeHash: snapshot.designerHash });
        return undefined;
      }
      if (designMatchesSnapshot(parseFormDesign(localText), snapshot)) {
        this.designerState.set(key, { localHash, vbeHash: snapshot.designerHash });
        return undefined;
      }
      const updated = await this.applyLocalDesignToVbe(project.name, component.name, localText, snapshot);
      if (updated) {
        this.designerState.set(key, { localHash, vbeHash: updated.designerHash });
        return updated.designerHash;
      }
      return undefined;
    } catch (error) {
      this.reportError(error);
      return undefined;
    }
  }

  /**
   * Reconcile .frm designer state when the code body is already in sync or unchanged.
   */
  private async reconcileDesignerForSync(
    project: VbeProjectInfo,
    component: VbeComponentInfo,
    localUri: string,
    localText: string,
    vbeCode: string,
    mapping: VbeSyncMapping,
    key: string,
  ): Promise<VbeSyncFileResult | undefined> {
    let snapshot: VbeFormDesignerSnapshot | undefined;
    try {
      snapshot = await this.getDesignerSnapshotQuiet(project.name, component.name);
    } catch {
      snapshot = undefined;
    }
    if (!snapshot) {
      return undefined;
    }
    const localHash = localDesignHash(localText);
    const state = this.designerState.get(key);
    const equivalent = designMatchesSnapshot(parseFormDesign(localText), snapshot);

    if (!state) {
      if (equivalent) {
        this.designerState.set(key, { localHash, vbeHash: snapshot.designerHash });
        return undefined;
      }
      // First sync where designer contents differ: be conservative and record a conflict.
      const conflict: VbeSyncConflict = {
        project: project.name,
        component: component.name,
        localUri,
        vbeCode,
        localCode: localText,
        detectedAt: Date.now(),
      };
      this.recordConflict(key, conflict);
      return {
        action: 'conflict',
        project: project.name,
        component: component.name,
        localUri,
        conflict,
      };
    }

    const localChanged = localHash !== state.localHash;
    const vbeChanged = snapshot.designerHash !== state.vbeHash;
    if (!localChanged && !vbeChanged) {
      return undefined;
    }
    if (localChanged && !vbeChanged) {
      try {
        const updated = await this.applyLocalDesignToVbe(project.name, component.name, localText, snapshot);
        if (updated) {
          this.designerState.set(key, { localHash, vbeHash: updated.designerHash });
          mapping.syncedAt = Date.now();
          return {
            action: 'pushed',
            project: project.name,
            component: component.name,
            localUri,
            codeHash: mapping.lastSyncedHash,
          };
        }
      } catch (error) {
        this.reportError(error);
        return {
          action: 'skipped',
          project: project.name,
          component: component.name,
          localUri,
          reason: 'designer-update-failed',
        };
      }
    }
    if (!localChanged && vbeChanged) {
      const body = stripVbeHeaders(localText);
      const newText = buildFormFileText(localText, component.name, body, snapshot);
      await this.host.writeText(localUri, newText);
      mapping.syncedAt = Date.now();
      this.designerState.set(key, {
        localHash: localDesignHash(newText),
        vbeHash: snapshot.designerHash,
      });
      return {
        action: 'pulled',
        project: project.name,
        component: component.name,
        localUri,
        codeHash: mapping.lastSyncedHash,
      };
    }
    if (equivalent) {
      this.designerState.set(key, { localHash, vbeHash: snapshot.designerHash });
      return undefined;
    }
    const conflict: VbeSyncConflict = {
      project: project.name,
      component: component.name,
      localUri,
      vbeCode,
      localCode: localText,
      detectedAt: Date.now(),
    };
    this.recordConflict(key, conflict);
    return {
      action: 'conflict',
      project: project.name,
      component: component.name,
      localUri,
      conflict,
    };
  }

  /* --------------------------- VBE change handlers ------------------------ */

  private handleComponentRenamed(event: VbeComponentRenameEvent): void {
    if (this.disposed) {
      return;
    }
    const oldKey = mappingKey(event.project, event.oldName);
    const newKey = mappingKey(event.project, event.newName);
    if (oldKey === newKey) {
      return;
    }
    const mapping = this.mappings.get(oldKey);
    if (mapping) {
      this.mappings.delete(oldKey);
      this.mappings.set(newKey, {
        ...mapping,
        component: event.newName,
        vbeUri: buildVbeUri(mapping.project, event.newName, mapping.kind),
      });
    }
    const conflict = this.conflicts.get(oldKey);
    if (conflict) {
      this.conflicts.delete(oldKey);
      this.conflicts.set(newKey, {
        ...conflict,
        project: event.project,
        component: event.newName,
      });
    }
    const state = this.designerState.get(oldKey);
    if (state) {
      this.designerState.delete(oldKey);
      this.designerState.set(newKey, state);
    }
    const timer = this.pendingTimers.get(oldKey);
    if (timer) {
      this.pendingTimers.delete(oldKey);
      const existing = this.pendingTimers.get(newKey);
      if (existing) {
        clearTimeout(existing);
      }
      this.pendingTimers.set(newKey, timer);
    }
  }

  private handleVbeChanges(changes: VbePollChange[]): void {
    if (this.disposed || this.currentMode === 'manual') {
      return;
    }
    for (const change of changes) {
      this.changeChain = this.changeChain
        .then(() => this.handleSingleVbeChange(change))
        .catch(error => this.reportError(error));
    }
  }

  private async handleSingleVbeChange(change: VbePollChange): Promise<void> {
    if (change.kind === 'componentRemoved' && change.component) {
      const key = mappingKey(change.project, change.component);
      this.mappings.delete(key);
      this.conflicts.delete(key);
      this.designerState.delete(key);
      return;
    }
    if (change.kind === 'projectStructureChanged') {
      return;
    }
    if (!change.component) {
      return;
    }
    const key = mappingKey(change.project, change.component);
    const mapping = this.mappings.get(key);
    if (!mapping || !mapping.localUri) {
      return;
    }
    const localUri = normalizeLocalUri(mapping.localUri);

    if (change.kind === 'codeChanged') {
      let vbeCode: string;
      if (typeof change.code === 'string') {
        vbeCode = change.code;
      } else {
        try {
          const codeResult = await this.manager.getComponentCode(mapping.project, mapping.component);
          vbeCode = codeResult.code;
        } catch (error) {
          this.reportError(error);
          return;
        }
      }
      const vbeHash = computeVbeHash(vbeCode);
      if (vbeHash === mapping.lastSyncedHash) {
        return; // echo of our own push
      }
      const localText = await this.host.readText(localUri);
      if (localText === undefined) {
        return;
      }
      const localHash = computeVbeHash(stripVbeHeaders(localText));
      if (localHash === vbeHash) {
        mapping.lastSyncedHash = vbeHash;
        mapping.syncedAt = Date.now();
        this.conflicts.delete(key);
        return;
      }
      if (localHash !== mapping.lastSyncedHash) {
        this.recordConflict(key, {
          project: mapping.project,
          component: mapping.component,
          localUri,
          vbeCode,
          localCode: localText,
          detectedAt: Date.now(),
        });
        return;
      }
      const info = this.findComponentInfo(mapping.project, mapping.component);
      const componentInfo = info?.component ?? {
        name: mapping.component,
        kind: mapping.kind,
        vbeType: mapping.kind === 'class' ? 2 : mapping.kind === 'form' ? 3 : mapping.kind === 'document' ? 100 : 1,
        lineCount: 0,
      } as VbeComponentInfo;
      const projectInfo = info?.project ?? {
        name: mapping.project,
        fileName: '',
        protection: 0,
        components: [componentInfo],
        references: [],
      } as VbeProjectInfo;
      const prepared = await this.buildLocalContentForVbe(projectInfo, componentInfo, localText, vbeCode);
      await this.host.writeText(localUri, prepared.text);
      mapping.lastSyncedHash = vbeHash;
      mapping.lastDirection = 'vbeToLocal';
      mapping.syncedAt = Date.now();
      this.conflicts.delete(key);
      if (prepared.snapshot) {
        this.designerState.set(key, {
          localHash: localDesignHash(prepared.text),
          vbeHash: prepared.snapshot.designerHash,
        });
      }
      return;
    }

    if (change.kind === 'designerChanged') {
      if (!this.syncDesigner || mapping.kind !== 'form') {
        return;
      }
      const snapshot = await this.getDesignerSnapshotQuiet(mapping.project, mapping.component);
      if (!snapshot) {
        return;
      }
      const state = this.designerState.get(key);
      if (state && snapshot.designerHash === state.vbeHash) {
        return; // echo of our own designer update
      }
      const localText = await this.host.readText(localUri);
      if (localText === undefined) {
        return;
      }
      const localHash = localDesignHash(localText);
      if (state && localHash !== state.localHash) {
        let vbeCode = '';
        try {
          vbeCode = (await this.manager.getComponentCode(mapping.project, mapping.component)).code;
        } catch {
          vbeCode = '';
        }
        this.recordConflict(key, {
          project: mapping.project,
          component: mapping.component,
          localUri,
          vbeCode,
          localCode: localText,
          detectedAt: Date.now(),
        });
        return;
      }
      if (!state && !designMatchesSnapshot(parseFormDesign(localText), snapshot)) {
        let vbeCode = '';
        try {
          vbeCode = (await this.manager.getComponentCode(mapping.project, mapping.component)).code;
        } catch {
          vbeCode = '';
        }
        this.recordConflict(key, {
          project: mapping.project,
          component: mapping.component,
          localUri,
          vbeCode,
          localCode: localText,
          detectedAt: Date.now(),
        });
        return;
      }
      const body = stripVbeHeaders(localText);
      const newText = buildFormFileText(localText, mapping.component, body, snapshot);
      await this.host.writeText(localUri, newText);
      this.designerState.set(key, {
        localHash: localDesignHash(newText),
        vbeHash: snapshot.designerHash,
      });
      mapping.syncedAt = Date.now();
      this.conflicts.delete(key);
    }
  }
}
