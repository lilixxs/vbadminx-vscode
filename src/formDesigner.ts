/**
 * .frm 设计段编辑工具（纯 Node/TS，不依赖 vscode 模块，可单测）。
 *
 * 只修改 `Begin ... End` 设计块，不触碰 `Attribute VB_Name` 之后的 VBA 代码；
 * 保留原文件的换行风格（CRLF / LF）。
 */
import {
  resolveControlType,
  type FormControl,
  type FormDesign,
} from './formDesign';
import {
  pointsToTwips,
  type VbeFormControlInfo,
  type VbeFormDesignerSnapshot,
} from './vbe/types';

export type FormPropertyValue = string | number | boolean;

export interface ControlBoundsTwips {
  left: number;
  top: number;
  width: number;
  height: number;
}

export interface EventHandlerResult {
  updatedText: string;
  line: number;
}

/** 支持的控件类型到 MSForms GUID 的映射（与 formDesign.ts 的 GUID_TYPES 保持一致）。 */
const CONTROL_GUIDS: Record<string, string> = {
  UserForm: 'C62A69F0-16DC-11CE-9E98-00AA00574A4F',
  CommandButton: 'D7053240-CE69-11CD-A777-00DD01143C57',
  Label: '978C9E23-D4B0-11CE-BF2D-00AA003F40D0',
  TextBox: '8BD21D10-EC42-11CE-9E0D-00AA006002F3',
  ListBox: '8BD21D20-EC42-11CE-9E0D-00AA006002F3',
  ComboBox: '8BD21D30-EC42-11CE-9E0D-00AA006002F3',
  CheckBox: '8BD21D40-EC42-11CE-9E0D-00AA006002F3',
  OptionButton: '8BD21D50-EC42-11CE-9E0D-00AA006002F3',
  ToggleButton: '8BD21D60-EC42-11CE-9E0D-00AA006002F3',
  Frame: '6E182020-F460-11CE-9BCD-00AA00608E01',
  Image: '4C599241-6926-101B-9992-00000B65C6F9',
  ScrollBar: 'DFD181E0-5E2F-11CE-A449-00AA004A803D',
  SpinButton: '79176FB0-B7F2-11CE-97EF-00AA006D2776',
  TabStrip: 'EAE50EB0-4A62-11CE-BED6-00AA00611080',
  MultiPage: '46E31370-3F7A-11CE-BED6-00AA00611080',
  Line: '3DF4CB1A-3B3A-11CE-BF2D-00AA003F40D0',
};

const KNOWN_TYPES = Object.keys(CONTROL_GUIDS);

const DEFAULT_SIZES: Record<string, { width: number; height: number }> = {
  CommandButton: { width: 1800, height: 480 },
  Label: { width: 2400, height: 320 },
  TextBox: { width: 2400, height: 400 },
  ComboBox: { width: 2400, height: 400 },
  ListBox: { width: 2400, height: 1200 },
  CheckBox: { width: 2000, height: 360 },
  OptionButton: { width: 2000, height: 360 },
  ToggleButton: { width: 1800, height: 480 },
  Frame: { width: 3000, height: 1600 },
  Image: { width: 2400, height: 1600 },
  ScrollBar: { width: 240, height: 1200 },
  SpinButton: { width: 240, height: 480 },
  TabStrip: { width: 3000, height: 1800 },
  MultiPage: { width: 3000, height: 1800 },
};

const CAPTION_TYPES = new Set([
  'CommandButton',
  'Label',
  'CheckBox',
  'OptionButton',
  'ToggleButton',
  'Frame',
]);

const BOOLEAN_PROPERTIES = new Set([
  'visible',
  'enabled',
  'locked',
  'default',
  'cancel',
  'multiline',
  'wordwrap',
  'autosize',
  'tabstop',
  'integralheight',
]);

const NUMERIC_PROPERTIES = new Set([
  'left',
  'top',
  'width',
  'height',
  'clientwidth',
  'clientheight',
  'tabindex',
  'backcolor',
  'forecolor',
  'fontsize',
  'fontbold',
  'fontitalic',
  'fontweight',
  'font.size',
  'font.weight',
  'maxlength',
  'listindex',
]);

const STRING_PROPERTIES = new Set([
  'caption',
  'text',
  'value',
  'fontname',
  'font.name',
  'controltiptext',
  'tag',
  'accelerator',
  'passwordchar',
]);

const CANONICAL_PROPERTY_NAMES: Record<string, string> = {
  caption: 'Caption',
  text: 'Text',
  left: 'Left',
  top: 'Top',
  width: 'Width',
  height: 'Height',
  clientwidth: 'ClientWidth',
  clientheight: 'ClientHeight',
  backcolor: 'BackColor',
  forecolor: 'ForeColor',
  visible: 'Visible',
  enabled: 'Enabled',
  tabindex: 'TabIndex',
  value: 'Value',
  fontname: 'FontName',
  fontsize: 'FontSize',
  fontbold: 'FontBold',
  fontitalic: 'FontItalic',
  locked: 'Locked',
  multiline: 'MultiLine',
  name: 'Name',
  'font.name': 'Font.Name',
  'font.size': 'Font.Size',
  'font.weight': 'Font.Weight',
  'font.italic': 'Font.Italic',
};

function canonicalPropertyName(name: string): string {
  return CANONICAL_PROPERTY_NAMES[name.trim().toLowerCase()] ?? name.trim();
}

function escapeRegExp(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function quoteVbaString(value: string): string {
  const trimmed = value.trim();
  if (trimmed.length >= 2 && trimmed.startsWith('"') && trimmed.endsWith('"')) {
    return trimmed;
  }
  return `"${value.replaceAll('"', '""')}"`;
}

function formatPropertyValue(propertyName: string, value: FormPropertyValue): string {
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) { return '0'; }
    return String(Math.round(value));
  }
  if (typeof value === 'boolean') {
    return value ? 'True' : 'False';
  }
  const text = value.replace(/[\r\n]+/g, ' ').trim();
  const lower = propertyName.toLowerCase();
  if (BOOLEAN_PROPERTIES.has(lower)) {
    const booleanText = text.toLowerCase();
    if (booleanText === 'true' || booleanText === '-1' || booleanText === '1') { return 'True'; }
    if (booleanText === 'false' || booleanText === '0' || booleanText === '') { return 'False'; }
    return text;
  }
  if (NUMERIC_PROPERTIES.has(lower)) {
    if (text === '') { return '0'; }
    // 保留数字与 &H...& 十六进制颜色；非数值按原样输出。
    return text;
  }
  if (STRING_PROPERTIES.has(lower)) {
    const booleanText = text.toLowerCase();
    if (lower === 'value') {
      if (booleanText === 'true' || booleanText === '-1' || booleanText === '1') { return 'True'; }
      if (booleanText === 'false' || booleanText === '0' || booleanText === '') { return 'False'; }
    }
    return quoteVbaString(value);
  }
  if (text.length >= 2 && text.startsWith('"') && text.endsWith('"')) { return text; }
  return text;
}

function formatPropertyLine(name: string, value: string): string {
  const padded = name.length >= 16 ? `${name} ` : name.padEnd(16);
  return `${padded}=   ${value}`;
}

function canonicalControlType(raw: string): string {
  const resolved = resolveControlType(raw);
  const resolvedLower = resolved.toLowerCase();
  for (const known of KNOWN_TYPES) {
    if (known.toLowerCase() === resolvedLower) { return known; }
  }
  const normalized = raw.trim().toLowerCase().replace(/^vb\./, '').replace(/^msforms\./, '');
  for (const known of KNOWN_TYPES) {
    if (known.toLowerCase() === normalized) { return known; }
  }
  return resolved;
}

interface ControlBlock {
  name: string;
  rawType: string;
  start: number;
  end: number;
  indent: string;
  parent?: ControlBlock;
  children: ControlBlock[];
}

/** 扫描设计段中的 Begin/End 块（忽略 BeginProperty/EndProperty 内部行）。 */
function scanDesignBlocks(lines: string[]): { root?: ControlBlock; blocks: ControlBlock[] } {
  const stack: Array<{ kind: 'control'; block: ControlBlock } | { kind: 'property' }> = [];
  const blocks: ControlBlock[] = [];
  let root: ControlBlock | undefined;

  for (let index = 0; index < lines.length; index += 1) {
    const line = lines[index] ?? '';
    const trimmed = line.trim();
    if (!trimmed) { continue; }

    if (/^BeginProperty\b/i.test(trimmed)) {
      stack.push({ kind: 'property' });
      continue;
    }
    if (/^EndProperty\b/i.test(trimmed)) {
      if (stack[stack.length - 1]?.kind === 'property') { stack.pop(); }
      continue;
    }
    if (/^Begin\s+/i.test(trimmed)) {
      const match = /^Begin\s+(\S+)\s+(\S+)/i.exec(trimmed);
      if (!match) { continue; }
      let parent: ControlBlock | undefined;
      for (let cursor = stack.length - 1; cursor >= 0; cursor -= 1) {
        const entry = stack[cursor]!;
        if (entry.kind === 'control') { parent = entry.block; break; }
      }
      const indent = /^\s*/.exec(line)?.[0] ?? '';
      const block: ControlBlock = {
        name: match[2]!,
        rawType: match[1]!,
        start: index,
        end: index,
        indent,
        parent,
        children: [],
      };
      if (parent) { parent.children.push(block); } else { root ??= block; }
      blocks.push(block);
      stack.push({ kind: 'control', block });
      continue;
    }
    if (/^End\s*$/i.test(trimmed)) {
      while (stack.length > 0 && stack[stack.length - 1]!.kind === 'property') { stack.pop(); }
      const entry = stack.pop();
      if (entry && entry.kind === 'control') {
        entry.block.end = index;
        if (entry.block === root && stack.length === 0) { break; }
      }
    }
  }

  return { root, blocks };
}

function resolveTargetBlock(
  blocks: ControlBlock[],
  root: ControlBlock,
  selector: string,
): ControlBlock | undefined {
  const name = selector.trim();
  if (!name) { return undefined; }
  if (name === '__FORM__' || name.toLowerCase() === root.name.toLowerCase()) { return root; }
  const exact = blocks.find(block => block !== root && block.name.toLowerCase() === name.toLowerCase());
  if (exact) { return exact; }
  // 兼容直接以根属性名指定根窗体。
  if (['clientwidth', 'clientheight', 'caption'].includes(name.toLowerCase())) { return root; }
  return undefined;
}

/**
 * 更新或插入控件（或根窗体）属性，只改设计段，不影响设计段之后的 VBA 代码。
 * 找不到设计段或目标控件时返回原文本。
 */
export function updateControlInFrmText(
  frmText: string,
  controlNameOrRoot: string,
  propertyPatch: Record<string, FormPropertyValue | undefined>,
): string {
  const eol = frmText.includes('\r\n') ? '\r\n' : '\n';
  const lines = frmText.split(/\r?\n/);
  const { root, blocks } = scanDesignBlocks(lines);
  if (!root) { return frmText; }
  const target = resolveTargetBlock(blocks, root, controlNameOrRoot);
  if (!target) { return frmText; }

  const entries = Object.entries(propertyPatch)
    .filter(([, value]) => value !== undefined)
    .map(([key, value]) => [canonicalPropertyName(key), value as FormPropertyValue] as const)
    .filter(([name]) => name.toLowerCase() !== 'name');
  if (entries.length === 0) { return frmText; }

  const directProperties = new Map<string, number>();
  let insertIndex = target.end;
  let childDepth = 0;
  let propertyDepth = 0;

  for (let index = target.start + 1; index < target.end; index += 1) {
    const line = lines[index] ?? '';
    const trimmed = line.trim();
    if (!trimmed || trimmed.startsWith("'")) { continue; }

    if (childDepth === 0 && propertyDepth === 0) {
      if (/^BeginProperty\b/i.test(trimmed)) {
        if (insertIndex === target.end) { insertIndex = index; }
        propertyDepth += 1;
        continue;
      }
      if (/^Begin\s+/i.test(trimmed)) {
        if (insertIndex === target.end) { insertIndex = index; }
        childDepth += 1;
        continue;
      }
      const match = /^\s*([A-Za-z][A-Za-z0-9_]*)\s*=/.exec(line);
      if (match) {
        directProperties.set(match[1]!.toLowerCase(), index);
        continue;
      }
    }

    if (/^BeginProperty\b/i.test(trimmed)) { propertyDepth += 1; }
    else if (/^EndProperty\b/i.test(trimmed)) { propertyDepth = Math.max(0, propertyDepth - 1); }
    else if (/^Begin\s+/i.test(trimmed)) { childDepth += 1; }
    else if (/^End\s*$/i.test(trimmed)) { childDepth = Math.max(0, childDepth - 1); }
  }

  const next = [...lines];
  const insertedLines: string[] = [];
  const propertyIndent = `${target.indent}   `;

  for (const [name, value] of entries) {
    const formatted = formatPropertyValue(name, value);
    const existingIndex = directProperties.get(name.toLowerCase());
    if (existingIndex !== undefined) {
      const existingLine = next[existingIndex] ?? '';
      const equalsIndex = existingLine.indexOf('=');
      if (equalsIndex >= 0) {
        const prefix = existingLine.slice(0, equalsIndex + 1);
        next[existingIndex] = `${prefix} ${formatted}`;
      } else {
        next[existingIndex] = `${propertyIndent}${formatPropertyLine(name, formatted)}`;
      }
    } else {
      insertedLines.push(`${propertyIndent}${formatPropertyLine(name, formatted)}`);
    }
  }

  if (insertedLines.length > 0) {
    next.splice(insertIndex, 0, ...insertedLines);
  }
  return next.join(eol);
}

/**
 * 在根窗体设计段末尾插入一个 MSForms 控件块。
 * 控件名重复或缺少设计段时返回原文本。
 */
export function addControlToFrmText(
  frmText: string,
  controlType: string,
  controlName: string,
  boundsTwips: Partial<ControlBoundsTwips> = {},
): string {
  const eol = frmText.includes('\r\n') ? '\r\n' : '\n';
  const lines = frmText.split(/\r?\n/);
  const { root, blocks } = scanDesignBlocks(lines);
  if (!root) { return frmText; }
  const name = controlName.trim();
  if (!name) { return frmText; }
  if (blocks.some(block => block.name.toLowerCase() === name.toLowerCase())) { return frmText; }

  const type = canonicalControlType(controlType.trim());
  const rawInput = controlType.trim();
  const guidMatch = /^\{?([0-9A-Fa-f-]{20,})\}?$/.exec(rawInput);
  const guid = guidMatch ? guidMatch[1]!.toUpperCase() : CONTROL_GUIDS[type];
  const rawType = guid ? `{${guid}}` : `VB.${type}`;
  const defaults = DEFAULT_SIZES[type] ?? { width: 1800, height: 480 };
  const left = Math.round(Number.isFinite(boundsTwips.left) ? boundsTwips.left! : 120);
  const top = Math.round(Number.isFinite(boundsTwips.top) ? boundsTwips.top! : 120);
  const width = Math.round(Number.isFinite(boundsTwips.width) && boundsTwips.width! > 0 ? boundsTwips.width! : defaults.width);
  const height = Math.round(Number.isFinite(boundsTwips.height) && boundsTwips.height! > 0 ? boundsTwips.height! : defaults.height);

  const properties: Array<[string, string]> = [];
  if (CAPTION_TYPES.has(type)) {
    properties.push(['Caption', quoteVbaString(name)]);
  } else if (type === 'TextBox' || type === 'ComboBox') {
    properties.push(['Text', '""']);
  }
  properties.push(
    ['Height', String(height)],
    ['Left', String(left)],
    ['Top', String(top)],
    ['Width', String(width)],
  );

  const childIndent = `${root.indent}   `;
  const propertyIndent = `${childIndent}   `;
  const blockLines = [
    `${childIndent}Begin ${rawType} ${name}`,
    ...properties.map(([key, value]) => `${propertyIndent}${formatPropertyLine(key, value)}`),
    `${childIndent}End`,
  ];

  lines.splice(root.end, 0, ...blockLines);
  return lines.join(eol);
}

/** 从设计段删除指定控件块（含其子控件）；不会删除根窗体。 */
export function removeControlFromFrmText(frmText: string, controlName: string): string {
  const eol = frmText.includes('\r\n') ? '\r\n' : '\n';
  const lines = frmText.split(/\r?\n/);
  const { root, blocks } = scanDesignBlocks(lines);
  if (!root) { return frmText; }
  const target = blocks.find(block => block !== root && block.name.toLowerCase() === controlName.trim().toLowerCase());
  if (!target) { return frmText; }
  lines.splice(target.start, target.end - target.start + 1);
  return lines.join(eol);
}

/**
 * 查找或追加 `<control>_<event>` 事件过程。
 * 返回的 `line` 是 0-based、事件过程函数体内的第一行（声明行下一行）。
 */
export function ensureEventHandlerInFrmText(
  frmText: string,
  controlName: string,
  eventName: string,
): EventHandlerResult {
  const eol = frmText.includes('\r\n') ? '\r\n' : '\n';
  const lines = frmText.split(/\r?\n/);
  const procName = `${controlName}_${eventName}`;
  const procPattern = new RegExp(
    `^\\s*(?:(?:Private|Public|Friend|Global)\\s+)?(?:Static\\s+)?Sub\\s+${escapeRegExp(procName)}\\s*\\(`,
    'i',
  );

  for (let index = 0; index < lines.length; index += 1) {
    if (procPattern.test(lines[index] ?? '')) {
      const bodyLine = Math.min(index + 1, lines.length - 1);
      return { updatedText: frmText, line: Math.max(0, bodyLine) };
    }
  }

  let prefix = frmText;
  if (prefix.length > 0) {
    if (!/\r?\n$/.test(prefix)) { prefix += eol; }
    if (!/(?:\r?\n){2}$/.test(prefix)) { prefix += eol; }
  }
  const updatedText = `${prefix}Private Sub ${procName}()${eol}${eol}End Sub${eol}`;
  const resultLines = updatedText.split(/\r?\n/);
  let declarationLine = -1;
  for (let index = resultLines.length - 1; index >= 0; index -= 1) {
    if (procPattern.test(resultLines[index] ?? '')) { declarationLine = index; break; }
  }
  const line = declarationLine >= 0
    ? Math.min(declarationLine + 1, resultLines.length - 1)
    : Math.max(0, resultLines.length - 2);
  return { updatedText, line };
}

function snapshotControlType(info: VbeFormControlInfo): string {
  const candidates = [info.type, info.progId].filter((item): item is string => typeof item === 'string' && item.trim().length > 0);
  for (const candidate of candidates) {
    const canonical = canonicalControlType(candidate);
    if (KNOWN_TYPES.includes(canonical)) { return canonical; }
    const lower = candidate.toLowerCase();
    for (const known of KNOWN_TYPES) {
      if (lower.includes(known.toLowerCase())) { return known; }
    }
  }
  return canonicalControlType(candidates[0] ?? 'Unknown');
}

/**
 * 把 VBE COM 设计器快照（单位 points）转换为 FormDesign（单位 twips），
 * 以便复用统一的 HTML 渲染与设计器编辑流程。
 */
export function vbeSnapshotToFormDesign(snapshot: VbeFormDesignerSnapshot): FormDesign {
  const rootProperties: Record<string, string> = {
    Caption: snapshot.caption,
    ClientWidth: String(pointsToTwips(snapshot.widthPt)),
    ClientHeight: String(pointsToTwips(snapshot.heightPt)),
  };
  if (snapshot.backColor !== undefined) { rootProperties['BackColor'] = String(snapshot.backColor); }
  if (snapshot.foreColor !== undefined) { rootProperties['ForeColor'] = String(snapshot.foreColor); }

  const children: FormControl[] = snapshot.controls.map(control => {
    const type = snapshotControlType(control);
    const properties: Record<string, string> = {
      Left: String(pointsToTwips(control.leftPt)),
      Top: String(pointsToTwips(control.topPt)),
      Width: String(pointsToTwips(control.widthPt)),
      Height: String(pointsToTwips(control.heightPt)),
      Visible: control.visible ? 'True' : 'False',
      Enabled: control.enabled ? 'True' : 'False',
      TabIndex: String(Number.isFinite(control.tabIndex) ? Math.round(control.tabIndex) : 0),
    };
    if (control.caption !== undefined) { properties['Caption'] = control.caption; }
    if (control.text !== undefined) { properties['Text'] = control.text; }
    if (control.value !== undefined) { properties['Value'] = control.value; }
    if (control.backColor !== undefined) { properties['BackColor'] = String(control.backColor); }
    if (control.foreColor !== undefined) { properties['ForeColor'] = String(control.foreColor); }
    if (control.fontName !== undefined) { properties['FontName'] = control.fontName; }
    if (control.fontSize !== undefined) { properties['FontSize'] = String(control.fontSize); }
    if (control.fontBold !== undefined) { properties['FontBold'] = control.fontBold ? 'True' : 'False'; }
    if (control.fontItalic !== undefined) { properties['FontItalic'] = control.fontItalic ? 'True' : 'False'; }

    return {
      name: control.name,
      type,
      rawType: control.progId ?? control.type,
      properties,
      children: [],
    };
  });

  return {
    root: {
      name: snapshot.component,
      type: 'UserForm',
      rawType: 'UserForm',
      properties: rootProperties,
      children,
    },
  };
}
