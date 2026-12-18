/**
 * 把解析后的窗体设计渲染成 HTML（不依赖 vscode 模块）。
 *
 * 坐标单位是 VBA 的 twip（1/1440 英寸），按 96 DPI 换算为像素（1 px = 15 twips）。
 * 渲染是“近似还原”：只表达位置、尺寸、常用样式和文本，不执行任何 VBA 代码。
 */
import {
  controlBold,
  controlCaption,
  controlEnabled,
  controlFontName,
  controlFontSize,
  controlItalic,
  controlVisible,
  oleColorToCss,
  parseNumericProperty,
  parsePropertyValue,
  type FormControl,
  type FormDesign,
} from './formDesign';

const TWIPS_PER_PIXEL = 15;

function escapeHtml(value: string): string {
  return value
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;');
}

function twipsToPx(value: number): number {
  return Math.round(value / TWIPS_PER_PIXEL);
}

function prop(control: FormControl, ...names: string[]): string | undefined {
  for (const name of names) {
    const value = control.properties[name];
    if (value !== undefined) { return value; }
  }
  return undefined;
}

function numeric(control: FormControl, names: string[], fallback = 0): number {
  return parseNumericProperty(prop(control, ...names), fallback);
}

function isTrue(value: string | undefined): boolean {
  return value === 'True' || value === '-1';
}

function fontSizePx(control: FormControl): number {
  return Math.max(6, Math.round(controlFontSize(control) * (96 / 72)));
}

function fontStyle(control: FormControl): string {
  return `font-family:${escapeHtml(controlFontName(control))},Tahoma,sans-serif;font-size:${fontSizePx(control)}px;`
    + `font-weight:${controlBold(control) ? 700 : 400};font-style:${controlItalic(control) ? 'italic' : 'normal'};`;
}

function foreground(control: FormControl, fallback = '#111111'): string {
  return oleColorToCss(prop(control, 'ForeColor'), fallback);
}

function background(control: FormControl, fallback: string): string {
  return oleColorToCss(prop(control, 'BackColor'), fallback);
}

function alignment(control: FormControl): string {
  const value = numeric(control, ['Alignment'], 0);
  return value === 1 ? 'right' : value === 2 ? 'center' : 'left';
}

function textValue(control: FormControl): string {
  return prop(control, 'Text', 'Value') ?? '';
}

function box(control: FormControl, className: string, inner: string, extra = ''): string {
  const left = numeric(control, ['Left']);
  const top = numeric(control, ['Top']);
  const width = numeric(control, ['Width'], 0);
  const height = numeric(control, ['Height'], 0);
  const style: string[] = [
    `left:${twipsToPx(left)}px`,
    `top:${twipsToPx(top)}px`,
    width > 0 ? `width:${twipsToPx(width)}px` : 'width:auto',
    height > 0 ? `height:${twipsToPx(height)}px` : 'height:auto',
    `color:${foreground(control)}`,
    fontStyle(control),
    extra,
  ];
  if (!controlVisible(control)) { style.push('display:none'); }
  return `<div class="control ${className}" style="${style.join(';')}">${inner}</div>`;
}

function captionHtml(control: FormControl): string {
  return escapeHtml(controlCaption(control));
}

function checkState(control: FormControl): boolean {
  return isTrue(prop(control, 'Value'));
}

function renderTextBox(control: FormControl): string {
  const text = escapeHtml(textValue(control));
  const align = alignment(control);
  return box(control, 'vba-textbox', `<span>${text}</span>`, `background:${background(control, '#ffffff')};text-align:${align};`);
}

function renderComboBox(control: FormControl): string {
  const text = escapeHtml(textValue(control));
  return box(control, 'vba-combobox', `<span class="grow">${text}</span><span class="arrow">▾</span>`, `background:${background(control, '#ffffff')};`);
}

function renderListBox(control: FormControl): string {
  return box(control, 'vba-listbox', '<div class="row"></div><div class="row"></div><div class="row"></div>', `background:${background(control, '#ffffff')};`);
}

function renderButton(control: FormControl): string {
  const pressed = control.type === 'ToggleButton' && checkState(control);
  const disabled = controlEnabled(control) ? '' : ' disabled';
  return box(control, `vba-button${pressed ? ' pressed' : ''}${disabled}`, `<span>${captionHtml(control)}</span>`, `background:${background(control, pressed ? '#d6d6d6' : '#f0f0f0')};`);
}

function renderCheck(control: FormControl): string {
  const checked = checkState(control);
  return box(control, 'vba-check', `<span class="mark">${checked ? '✓' : ''}</span><span class="grow">${captionHtml(control)}</span>`, 'background:transparent;');
}

function renderOption(control: FormControl): string {
  const checked = checkState(control);
  return box(control, 'vba-option', `<span class="mark">${checked ? '●' : ''}</span><span class="grow">${captionHtml(control)}</span>`, 'background:transparent;');
}

function renderScrollBar(control: FormControl): string {
  const width = numeric(control, ['Width']);
  const height = numeric(control, ['Height']);
  const vertical = height >= width;
  return box(control, `vba-scroll ${vertical ? 'vertical' : 'horizontal'}`, '<div class="thumb"></div>', `background:${background(control, '#e6e6e6')};`);
}

function renderSpin(control: FormControl): string {
  return box(control, 'vba-spin', '<div class="up">▴</div><div class="down">▾</div>', `background:${background(control, '#f0f0f0')};`);
}

function renderImage(control: FormControl): string {
  return box(control, 'vba-image', '<span>Image</span>', 'background:#dcdcdc;');
}

function renderLine(control: FormControl): string {
  return box(control, 'vba-line', '', 'background:#7a7a7a;');
}

function renderContainer(control: FormControl, children: string, tabs = false): string {
  const caption = captionHtml(control);
  const header = tabs
    ? `<div class="vba-tab">${caption || '&nbsp;'}</div>`
    : caption ? `<div class="vba-frame-caption">${caption}</div>` : '';
  return box(control, `vba-container${tabs ? ' tabs' : ''}`, `${header}<div class="vba-client">${children}</div>`, `background:${background(control, '#f0f0f0')};`);
}

function renderUnknown(control: FormControl): string {
  return box(control, 'vba-unknown', `<span>${escapeHtml(control.type)}</span>`, 'border:1px dashed #999;background:transparent;');
}

function renderControl(control: FormControl): string {
  const children = control.children.map(renderControl).join('');
  switch (control.type) {
    case 'CommandButton':
    case 'ToggleButton':
      return renderButton(control);
    case 'Label':
      return box(control, 'vba-label', `<span>${captionHtml(control)}</span>`, `background:${background(control, 'transparent')};text-align:${alignment(control)};`);
    case 'TextBox':
      return renderTextBox(control);
    case 'ComboBox':
      return renderComboBox(control);
    case 'ListBox':
      return renderListBox(control);
    case 'CheckBox':
      return renderCheck(control);
    case 'OptionButton':
      return renderOption(control);
    case 'ScrollBar':
      return renderScrollBar(control);
    case 'SpinButton':
      return renderSpin(control);
    case 'Image':
      return renderImage(control);
    case 'Line':
      return renderLine(control);
    case 'Frame':
      return renderContainer(control, children);
    case 'TabStrip':
    case 'MultiPage':
      return renderContainer(control, children, true);
    case 'UserForm':
      return children;
    default:
      return renderUnknown(control);
  }
}

/** 渲染窗体内部（stage）的 HTML。 */
export function renderFormBody(model: FormDesign, emptyText = ''): string {
  const root = model.root;
  if (!root || root.children.length === 0) {
    return emptyText ? `<div class="empty">${escapeHtml(emptyText)}</div>` : '';
  }
  return root.children.map(renderControl).join('');
}

/** 计算窗体客户区尺寸（twips），缺失时按子控件范围推断。 */
export function formClientSize(model: FormDesign): { width: number; height: number } {
  const root = model.root;
  if (!root) { return { width: 4560, height: 3015 }; }
  let width = numeric(root, ['ClientWidth', 'Width'], 0);
  let height = numeric(root, ['ClientHeight', 'Height'], 0);
  if (width <= 0 || height <= 0) {
    for (const child of root.children) {
      width = Math.max(width, numeric(child, ['Left']) + numeric(child, ['Width']));
      height = Math.max(height, numeric(child, ['Top']) + numeric(child, ['Height']));
    }
  }
  return { width: width > 0 ? width : 4560, height: height > 0 ? height : 3015 };
}

export interface FormPageOptions {
  nonce: string;
  title: string;
  hint: string;
  emptyText: string;
  /** 非空时在页面上方显示推断提示。 */
  notice?: string;
}

/** 生成完整的 WebView 文档；热更新时用 postMessage 替换 #stage。 */
export function renderFormPage(model: FormDesign, options: FormPageOptions): string {
  const size = formClientSize(model);
  const root = model.root;
  const caption = root ? controlCaption(root) || root.name : options.title;
  const stageWidth = twipsToPx(size.width);
  const stageHeight = twipsToPx(size.height);
  const body = renderFormBody(model, options.emptyText);
  return `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; script-src 'nonce-${options.nonce}';"> 
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>${escapeHtml(options.title)}</title>
<style nonce="${options.nonce}">
  html, body { margin: 0; padding: 0; }
  body {
    font-family: var(--vscode-font-family, "Segoe UI", Tahoma, sans-serif);
    color: var(--vscode-foreground, #333);
    background: var(--vscode-editor-background, #ffffff);
    padding: 16px;
  }
  .meta { display: flex; align-items: baseline; gap: 12px; margin-bottom: 12px; font-size: 12px; }
  .meta .title { font-size: 13px; font-weight: 600; }
  .meta .hint { opacity: .65; }
  .notice { margin: 0 0 10px; padding: 8px 10px; border-left: 3px solid #d0a300; background: rgba(208,163,0,.14); border-radius: 3px; font-size: 12px; line-height: 1.45; }
  .window { display: inline-block; max-width: 100%; border: 1px solid #b8b8b8; border-radius: 6px; overflow: hidden; box-shadow: 0 10px 28px rgba(0,0,0,.22); background: #f0f0f0; }
  .titlebar { height: 28px; display: flex; align-items: center; gap: 8px; padding: 0 10px; background: linear-gradient(#fdfdfd, #e8e8e8); border-bottom: 1px solid #c8c8c8; font-size: 12px; color: #222; }
  .titlebar .dot { width: 9px; height: 9px; border-radius: 50%; background: #4a90d9; flex: none; }
  .titlebar .caption { flex: 1; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .titlebar .close { width: 16px; height: 16px; display: grid; place-items: center; color: #666; font-size: 13px; }
  .stage { position: relative; overflow: hidden; background: #f0f0f0; }
  .stage.scroll { overflow: auto; }
  .control { position: absolute; box-sizing: border-box; }
  .vba-button { display: flex; align-items: center; justify-content: center; border: 1px solid #7a7a7a; border-radius: 2px; box-shadow: inset 0 1px 0 rgba(255,255,255,.8); overflow: hidden; padding: 0 6px; }
  .vba-button.pressed { box-shadow: inset 0 1px 3px rgba(0,0,0,.25); }
  .vba-button.disabled { color: #8a8a8a; }
  .vba-label { overflow: hidden; white-space: pre-wrap; }
  .vba-textbox { display: flex; align-items: center; border: 1px solid #7a7a7a; padding: 0 5px; overflow: hidden; white-space: pre; }
  .vba-combobox { display: flex; align-items: center; border: 1px solid #7a7a7a; padding-left: 5px; overflow: hidden; }
  .vba-combobox .arrow { flex: none; width: 18px; text-align: center; border-left: 1px solid #a0a0a0; background: #ececec; height: 100%; display: flex; align-items: center; justify-content: center; }
  .vba-combobox .grow, .vba-check .grow, .vba-option .grow { overflow: hidden; white-space: nowrap; text-overflow: ellipsis; flex: 1; }
  .vba-listbox { border: 1px solid #7a7a7a; padding: 3px 5px; overflow: hidden; }
  .vba-listbox .row { height: 1.5em; border-bottom: 1px solid rgba(0,0,0,.05); }
  .vba-check, .vba-option { display: flex; align-items: center; gap: 5px; overflow: hidden; }
  .vba-check .mark, .vba-option .mark { width: 13px; height: 13px; display: inline-grid; place-items: center; flex: none; border: 1px solid #7a7a7a; background: #fff; font-size: 11px; line-height: 1; }
  .vba-option .mark { border-radius: 50%; }
  .vba-scroll { border: 1px solid #a8a8a8; background: #e9e9e9; display: flex; overflow: hidden; }
  .vba-scroll .thumb { background: #c5c5c5; border: 1px solid #a8a8a8; box-sizing: border-box; }
  .vba-scroll.vertical .thumb { width: 100%; height: 40%; }
  .vba-scroll.horizontal .thumb { height: 100%; width: 40%; }
  .vba-spin { display: flex; flex-direction: column; border: 1px solid #7a7a7a; }
  .vba-spin > div { flex: 1; display: grid; place-items: center; font-size: 8px; background: #f2f2f2; }
  .vba-spin .up { border-bottom: 1px solid #b0b0b0; }
  .vba-image { display: grid; place-items: center; color: #777; border: 1px solid #9a9a9a; background-image: linear-gradient(45deg, #d6d6d6 25%, transparent 25%, transparent 75%, #d6d6d6 75%), linear-gradient(45deg, #d6d6d6 25%, transparent 25%, transparent 75%, #d6d6d6 75%); background-size: 12px 12px; background-position: 0 0, 6px 6px; }
  .vba-line { min-height: 1px; }
  .vba-container { border: 1px solid #a0a0a0; overflow: visible; }
  .vba-frame-caption, .vba-tab { position: absolute; left: 6px; top: -8px; padding: 0 3px; font-size: 11px; background: #f0f0f0; color: #333; white-space: nowrap; }
  .vba-container.tabs { border-top: none; }
  .vba-container.tabs .vba-tab { top: 0; left: 0; height: 20px; display: flex; align-items: center; padding: 0 10px; border: 1px solid #a0a0a0; border-bottom: none; background: #f7f7f7; }
  .vba-container .vba-client { position: absolute; inset: 0; overflow: hidden; }
  .vba-container.tabs .vba-client { top: 20px; }
  .vba-unknown { display: grid; place-items: center; color: #888; font-size: 11px; }
  .empty { opacity: .7; font-size: 13px; }
  .error { color: var(--vscode-errorForeground, #c33); }
</style>
</head>
<body>
  <div class="meta"><span class="title" id="banner">${escapeHtml(options.title)}</span><span class="hint" id="hint">${escapeHtml(options.hint)}</span></div>
  <div class="notice" id="notice" style="display:${options.notice ? 'block' : 'none'}">${escapeHtml(options.notice ?? '')}</div>
  <div class="window" id="window">
    <div class="titlebar">
      <span class="dot"></span>
      <span class="caption" id="form-caption">${escapeHtml(caption)}</span>
      <span class="close">✕</span>
    </div>
    <div class="stage" id="stage" style="width:${stageWidth}px;height:${stageHeight}px">${body}</div>
  </div>
<script nonce="${options.nonce}">
  (function () {
    const stage = document.getElementById('stage');
    const banner = document.getElementById('banner');
    const caption = document.getElementById('form-caption');
    const notice = document.getElementById('notice');
    window.addEventListener('message', function (event) {
      const data = event.data;
      if (!data || data.type !== 'render') { return; }
      stage.innerHTML = data.html;
      stage.style.width = data.width + 'px';
      stage.style.height = data.height + 'px';
      banner.textContent = data.title;
      caption.textContent = data.caption || data.title;
      if (data.notice !== undefined) {
        notice.textContent = data.notice;
        notice.style.display = data.notice ? 'block' : 'none';
      }
    });
  })();
</script>
</body>
</html>`;
}

/** 供热更新使用的数据：stage 内部 HTML 与尺寸。 */
export function buildRenderPayload(model: FormDesign, title: string, emptyText: string, notice?: string): { html: string; width: number; height: number; title: string; caption: string; notice: string } {
  const size = formClientSize(model);
  const root = model.root;
  return {
    html: renderFormBody(model, emptyText),
    width: twipsToPx(size.width),
    height: twipsToPx(size.height),
    title,
    caption: root ? controlCaption(root) || root.name : '',
    notice: notice ?? '',
  };
}

// 保持导出面稳定，便于测试直接断言属性解析工具。
export { parsePropertyValue, parseNumericProperty };

export interface InteractiveLabels {
  designer: string;
  vbe: string;
  preview: string;
  toolbox: string;
  inspector: string;
  deleteControl: string;
  vbeLive: string;
  vbeRefresh: string;
  vbeFocusDock: string;
  vbeShowCodeWindow: string;
  vbeConnect: string;
  vbeOffline: string;
  vbeOfflineHint: string;
  vbeDockBeside?: string;
  vbePopout?: string;
  vbePause?: string;
  vbeResume?: string;
}

export const DEFAULT_INTERACTIVE_LABELS: Required<InteractiveLabels> = {
  designer: '设计器',
  vbe: 'VBE 原生界面',
  preview: '只读预览',
  toolbox: '工具箱',
  inspector: '属性',
  deleteControl: 'Delete',
  vbeLive: '实时刷新 (800ms)',
  vbeRefresh: '刷新',
  vbeFocusDock: '前置/贴靠原生 VBE 窗口',
  vbeShowCodeWindow: '打开 VBE 代码窗口',
  vbeConnect: '连接 VBE',
  vbeOffline: '未连接 VBE 原生界面',
  vbeOfflineHint: '请先启动并连接 VBE 宿主（Excel / Access 等），再查看原生设计器窗口。',
  vbeDockBeside: '贴靠到编辑器旁 (Dock Beside)',
  vbePopout: '弹出/前置原生 VBE 窗口',
  vbePause: '暂停实时刷新',
  vbeResume: '恢复实时刷新',
};

export interface InitialVbeFrame {
  pngBase64: string;
  title?: string;
  width?: number;
  height?: number;
}

export interface InteractiveFormPageOptions extends FormPageOptions {
  mode?: 'designer' | 'vbe' | 'preview';
  formName?: string;
  project?: string;
  vbeConnected?: boolean;
  vbeMessage?: string;
  initialVbeFrame?: InitialVbeFrame;
  labels?: Partial<InteractiveLabels>;
}

export interface DesignerPayload {
  model: FormDesign;
  html: string;
  width: number;
  height: number;
  title: string;
  caption: string;
  notice: string;
  formName: string;
  hint: string;
  vbeConnected: boolean;
  project: string;
}

/** 构建设计器热更新载荷：保留旧 buildRenderPayload 的字段语义，并附带可序列化模型。 */
export function buildDesignerPayload(
  model: FormDesign,
  title: string,
  emptyText: string,
  notice?: string,
  extra: { formName?: string; vbeConnected?: boolean; project?: string; hint?: string } = {},
): DesignerPayload {
  const base = buildRenderPayload(model, title, emptyText, notice);
  return {
    model,
    ...base,
    formName: extra.formName ?? model.root?.name ?? '',
    hint: extra.hint ?? '',
    vbeConnected: extra.vbeConnected ?? false,
    project: extra.project ?? '',
  };
}

function serializeForScript(value: unknown): string {
  return JSON.stringify(value)
    .replaceAll('<', '\\u003c')
    .replaceAll('>', '\\u003e')
    .replaceAll('&', '\\u0026')
    .replaceAll('\u2028', '\\u2028')
    .replaceAll('\u2029', '\\u2029');
}

function safeBase64DataUrl(frame: InitialVbeFrame | undefined): string {
  if (!frame || typeof frame.pngBase64 !== 'string') { return ''; }
  const cleaned = frame.pngBase64.replace(/\s+/g, '');
  if (!cleaned || !/^[A-Za-z0-9+/=]+$/.test(cleaned)) { return ''; }
  return `data:image/png;base64,${cleaned}`;
}

const TOOLBOX_ITEMS: Array<{ tool: string; label: string; hint: string }> = [
  { tool: 'pointer', label: 'Pointer', hint: 'Select / move / resize' },
  { tool: 'Label', label: 'Label', hint: 'Label' },
  { tool: 'TextBox', label: 'TextBox', hint: 'TextBox' },
  { tool: 'CommandButton', label: 'CommandButton', hint: 'CommandButton' },
  { tool: 'CheckBox', label: 'CheckBox', hint: 'CheckBox' },
  { tool: 'OptionButton', label: 'OptionButton', hint: 'OptionButton' },
  { tool: 'ComboBox', label: 'ComboBox', hint: 'ComboBox' },
  { tool: 'ListBox', label: 'ListBox', hint: 'ListBox' },
  { tool: 'Frame', label: 'Frame', hint: 'Frame' },
  { tool: 'Image', label: 'Image', hint: 'Image' },
  { tool: 'ScrollBar', label: 'ScrollBar', hint: 'ScrollBar' },
  { tool: 'SpinButton', label: 'SpinButton', hint: 'SpinButton' },
];

/**
 * 生成升级后的交互式页面：设计器 / VBE 原生界面 / 只读预览三模式。
 * 严格 CSP，所有动态文本与属性经转义；脚本仅通过 nonce 加载。
 */
export function renderInteractiveFormPage(model: FormDesign, options: InteractiveFormPageOptions): string {
  const labels: Required<InteractiveLabels> = { ...DEFAULT_INTERACTIVE_LABELS, ...options.labels };
  const size = formClientSize(model);
  const root = model.root;
  const stageWidth = twipsToPx(size.width);
  const stageHeight = twipsToPx(size.height);
  const caption = root ? controlCaption(root) || root.name : options.title;
  const body = renderFormBody(model, options.emptyText);
  const initialMode = options.mode ?? 'designer';
  const formName = options.formName ?? root?.name ?? '';
  const payload = buildDesignerPayload(model, options.title, options.emptyText, options.notice, {
    formName,
    vbeConnected: options.vbeConnected ?? false,
    project: options.project,
    hint: options.hint,
  });
  const initialState = {
    ...payload,
    mode: initialMode,
    vbeMessage: options.vbeMessage ?? '',
    vbeFrame: options.initialVbeFrame ?? null,
    vbeLabels: {
      pause: labels.vbePause,
      resume: labels.vbeResume,
    },
  };
  const initialJson = serializeForScript(initialState);
  const initialFrameUrl = safeBase64DataUrl(options.initialVbeFrame);

  const toolboxHtml = TOOLBOX_ITEMS.map(item => {
    const active = item.tool === 'pointer' ? ' active' : '';
    const draggable = item.tool === 'pointer' ? 'false' : 'true';
    return `<button type="button" class="tool${active}" data-tool="${escapeHtml(item.tool)}" title="${escapeHtml(item.hint)}" draggable="${draggable}"><span class="tool-name">${escapeHtml(item.label)}</span></button>`;
  }).join('\n        ');

  const modeButtons = (['designer', 'vbe', 'preview'] as const).map(mode => {
    const label = mode === 'designer' ? labels.designer : mode === 'vbe' ? labels.vbe : labels.preview;
    return `<button type="button" class="mode-btn" data-mode="${mode}">${escapeHtml(label)}</button>`;
  }).join('\n      ');

  const vbeTitle = options.initialVbeFrame?.title
    ? escapeHtml(options.initialVbeFrame.title)
    : 'VBE';

  return `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; script-src 'nonce-${escapeHtml(options.nonce)}'; img-src data:;">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>${escapeHtml(options.title)}</title>
<style nonce="${escapeHtml(options.nonce)}">
  [hidden] { display: none !important; }
  html, body { margin: 0; padding: 0; height: 100%; }
  body {
    font-family: var(--vscode-font-family, "Segoe UI", Tahoma, sans-serif);
    color: var(--vscode-foreground, #333);
    background: var(--vscode-editor-background, #ffffff);
    font-size: 13px;
    display: flex;
    flex-direction: column;
    min-height: 100vh;
  }
  .toolbar { display: flex; align-items: center; gap: 10px; padding: 8px 12px; border-bottom: 1px solid var(--vscode-panel-border, #d0d0d0); background: var(--vscode-sideBar-background, #f5f5f5); flex-wrap: wrap; }
  .toolbar .title { font-weight: 600; font-size: 14px; margin-right: 8px; }
  .toolbar .hint { opacity: .65; font-size: 12px; }
  .mode-switch { display: inline-flex; border: 1px solid var(--vscode-panel-border, #b8b8b8); border-radius: 4px; overflow: hidden; }
  .mode-btn { border: none; background: transparent; padding: 5px 12px; cursor: pointer; color: inherit; font: inherit; border-right: 1px solid var(--vscode-panel-border, #b8b8b8); }
  .mode-btn:last-child { border-right: none; }
  .mode-btn:hover { background: rgba(127,127,127,.12); }
  .mode-btn.active { background: #0078d7; color: #fff; }
  .notice { margin: 8px 12px 0; padding: 8px 10px; border-left: 3px solid #d0a300; background: rgba(208,163,0,.14); border-radius: 3px; font-size: 12px; line-height: 1.45; }
  .main { flex: 1; display: grid; grid-template-columns: 148px minmax(0, 1fr) 270px; gap: 0; min-height: 0; }
  .panel { overflow: auto; padding: 10px; background: var(--vscode-sideBar-background, #f7f7f7); border-right: 1px solid var(--vscode-panel-border, #d0d0d0); }
  .panel.inspector { border-right: none; border-left: 1px solid var(--vscode-panel-border, #d0d0d0); }
  .panel h3 { margin: 0 0 8px; font-size: 11px; text-transform: uppercase; letter-spacing: .06em; opacity: .7; }
  .tool { display: block; width: 100%; text-align: left; padding: 6px 8px; margin-bottom: 4px; border: 1px solid transparent; border-radius: 3px; background: transparent; color: inherit; cursor: pointer; font: inherit; font-size: 12px; }
  .tool:hover { background: rgba(127,127,127,.12); }
  .tool.active { background: #0078d7; color: #fff; border-color: #0060a8; }
  .tool[data-tool="pointer"] { font-weight: 600; border-bottom: 1px solid var(--vscode-panel-border, #d0d0d0); border-radius: 0; margin-bottom: 6px; }
  .workspace { position: relative; overflow: auto; padding: 20px; background: var(--vscode-editor-background, #ffffff); }
  body.mode-vbe .main { grid-template-columns: minmax(0, 1fr); }
  body.mode-vbe .panel { display: none; }
  body.mode-preview .main { grid-template-columns: minmax(0, 1fr); }
  body.mode-preview .panel { display: none; }
  body.mode-preview .workspace { display: flex; justify-content: center; align-items: flex-start; }
  .window { display: inline-block; max-width: 100%; border: 1px solid #b8b8b8; border-radius: 6px; overflow: hidden; box-shadow: 0 10px 28px rgba(0,0,0,.22); background: #f0f0f0; }
  .window.designer-window { overflow: visible; }
  .titlebar { height: 28px; display: flex; align-items: center; gap: 8px; padding: 0 10px; background: linear-gradient(#fdfdfd, #e8e8e8); border-bottom: 1px solid #c8c8c8; font-size: 12px; color: #222; }
  .titlebar .dot { width: 9px; height: 9px; border-radius: 50%; background: #4a90d9; flex: none; }
  .titlebar .caption { flex: 1; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .titlebar .close { width: 16px; height: 16px; display: grid; place-items: center; color: #666; font-size: 13px; }
  .stage { position: relative; overflow: hidden; background: #f0f0f0; }
  .stage.designer-stage { overflow: visible; background-color: #f0f0f0; background-image: radial-gradient(#c6c6c6 1px, transparent 1px); background-size: 8px 8px; cursor: default; }
  .stage.designer-stage.form-selected { outline: 2px dashed #0078d7; outline-offset: 2px; }
  .control { position: absolute; box-sizing: border-box; cursor: default; user-select: none; }
  body.mode-designer .stage.designer-stage .control { cursor: move; }
  .vba-button { display: flex; align-items: center; justify-content: center; border: 1px solid #7a7a7a; border-radius: 2px; box-shadow: inset 0 1px 0 rgba(255,255,255,.8); overflow: hidden; padding: 0 6px; }
  .vba-button.pressed { box-shadow: inset 0 1px 3px rgba(0,0,0,.25); }
  .vba-button.disabled { color: #8a8a8a; }
  .vba-label { overflow: hidden; white-space: pre-wrap; }
  .vba-textbox { display: flex; align-items: center; border: 1px solid #7a7a7a; padding: 0 5px; overflow: hidden; white-space: pre; }
  .vba-combobox { display: flex; align-items: center; border: 1px solid #7a7a7a; padding-left: 5px; overflow: hidden; }
  .vba-combobox .arrow { flex: none; width: 18px; text-align: center; border-left: 1px solid #a0a0a0; background: #ececec; height: 100%; display: flex; align-items: center; justify-content: center; }
  .vba-combobox .grow, .vba-check .grow, .vba-option .grow { overflow: hidden; white-space: nowrap; text-overflow: ellipsis; flex: 1; }
  .vba-listbox { border: 1px solid #7a7a7a; padding: 3px 5px; overflow: hidden; }
  .vba-listbox .row { height: 1.5em; border-bottom: 1px solid rgba(0,0,0,.05); }
  .vba-check, .vba-option { display: flex; align-items: center; gap: 5px; overflow: hidden; }
  .vba-check .mark, .vba-option .mark { width: 13px; height: 13px; display: inline-grid; place-items: center; flex: none; border: 1px solid #7a7a7a; background: #fff; font-size: 11px; line-height: 1; }
  .vba-option .mark { border-radius: 50%; }
  .vba-scroll { border: 1px solid #a8a8a8; background: #e9e9e9; display: flex; overflow: hidden; }
  .vba-scroll .thumb { background: #c5c5c5; border: 1px solid #a8a8a8; box-sizing: border-box; }
  .vba-scroll.vertical .thumb { width: 100%; height: 40%; }
  .vba-scroll.horizontal .thumb { height: 100%; width: 40%; }
  .vba-spin { display: flex; flex-direction: column; border: 1px solid #7a7a7a; }
  .vba-spin > div { flex: 1; display: grid; place-items: center; font-size: 8px; background: #f2f2f2; }
  .vba-spin .up { border-bottom: 1px solid #b0b0b0; }
  .vba-image { display: grid; place-items: center; color: #777; border: 1px solid #9a9a9a; background-image: linear-gradient(45deg, #d6d6d6 25%, transparent 25%, transparent 75%, #d6d6d6 75%), linear-gradient(45deg, #d6d6d6 25%, transparent 25%, transparent 75%, #d6d6d6 75%); background-size: 12px 12px; background-position: 0 0, 6px 6px; }
  .vba-line { min-height: 1px; }
  .vba-container { border: 1px solid #a0a0a0; overflow: visible; }
  .vba-frame-caption, .vba-tab { position: absolute; left: 6px; top: -8px; padding: 0 3px; font-size: 11px; background: #f0f0f0; color: #333; white-space: nowrap; }
  .vba-container.tabs { border-top: none; }
  .vba-container.tabs .vba-tab { top: 0; left: 0; height: 20px; display: flex; align-items: center; padding: 0 10px; border: 1px solid #a0a0a0; border-bottom: none; background: #f7f7f7; }
  .vba-container .vba-client { position: absolute; inset: 0; overflow: hidden; }
  .vba-container.tabs .vba-client { top: 20px; }
  .vba-unknown { display: grid; place-items: center; color: #888; font-size: 11px; }
  .empty { opacity: .7; font-size: 13px; }
  .selection-box { position: absolute; border: 1px solid #0078d7; pointer-events: none; z-index: 30; box-sizing: border-box; }
  .handle { position: absolute; width: 8px; height: 8px; background: #fff; border: 1px solid #0078d7; box-sizing: border-box; pointer-events: auto; }
  .handle.h-nw { left: -4px; top: -4px; cursor: nwse-resize; }
  .handle.h-n { left: calc(50% - 4px); top: -4px; cursor: ns-resize; }
  .handle.h-ne { right: -4px; top: -4px; cursor: nesw-resize; }
  .handle.h-e { right: -4px; top: calc(50% - 4px); cursor: ew-resize; }
  .handle.h-se { right: -4px; bottom: -4px; cursor: nwse-resize; }
  .handle.h-s { left: calc(50% - 4px); bottom: -4px; cursor: ns-resize; }
  .handle.h-sw { left: -4px; bottom: -4px; cursor: nesw-resize; }
  .handle.h-w { left: -4px; top: calc(50% - 4px); cursor: ew-resize; }
  .inspector .field { display: grid; grid-template-columns: 78px minmax(0, 1fr); align-items: center; gap: 6px; margin-bottom: 6px; }
  .inspector label { font-size: 11px; opacity: .8; }
  .inspector input, .inspector select { width: 100%; box-sizing: border-box; padding: 3px 5px; font: inherit; font-size: 12px; background: var(--vscode-input-background, #fff); color: var(--vscode-input-foreground, #222); border: 1px solid var(--vscode-input-border, #c0c0c0); border-radius: 2px; }
  .inspector input:disabled, .inspector select:disabled { opacity: .5; }
  .inspector .danger { width: 100%; margin-top: 10px; padding: 6px 8px; border: 1px solid #c33; background: rgba(204,51,51,.08); color: #c33; border-radius: 3px; cursor: pointer; font: inherit; }
  .inspector .danger:disabled { opacity: .4; cursor: not-allowed; }
  .inspector .selected-name { font-size: 11px; opacity: .7; margin-bottom: 8px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .vbe-pane { display: flex; flex-direction: column; gap: 10px; }
  .vbe-controls { display: flex; align-items: center; gap: 8px; flex-wrap: wrap; }
  .vbe-controls button { padding: 4px 10px; border: 1px solid var(--vscode-button-border, #b8b8b8); background: var(--vscode-button-secondaryBackground, #e8e8e8); color: inherit; border-radius: 3px; cursor: pointer; font: inherit; font-size: 12px; }
  .vbe-controls button:hover { filter: brightness(.96); }
  .badge { font-size: 11px; padding: 2px 8px; border-radius: 10px; background: rgba(127,127,127,.2); }
  .badge.ok { background: rgba(40,167,69,.2); color: #1e7e34; }
  .badge.off { background: rgba(204,51,51,.18); color: #b02a2a; }
  .vbe-frame-wrap { position: relative; min-height: 320px; border: 1px solid var(--vscode-panel-border, #c8c8c8); border-radius: 4px; background: #1e1e1e; display: flex; align-items: flex-start; justify-content: center; padding: 12px; overflow: auto; }
  #vbe-frame { max-width: 100%; height: auto; border: 1px solid #666; box-shadow: 0 6px 18px rgba(0,0,0,.35); background: #fff; cursor: pointer; }
  #vbe-frame:hover { border-color: #0078d7; }
  .vbe-stats { margin-left: auto; display: inline-flex; align-items: center; gap: 6px; font-size: 11px; opacity: .85; font-variant-numeric: tabular-nums; white-space: nowrap; }
  .vbe-stats .stat { padding: 1px 6px; border-radius: 3px; background: rgba(127,127,127,.16); }
  .vbe-hint { font-size: 11px; opacity: .65; }
  .offline { display: flex; flex-direction: column; align-items: center; gap: 8px; padding: 40px 20px; color: #eee; text-align: center; }
  .offline .muted { opacity: .7; font-size: 12px; max-width: 420px; }
  .offline button { padding: 6px 16px; border: none; border-radius: 3px; background: #0078d7; color: #fff; cursor: pointer; font: inherit; }
  .toast { position: fixed; right: 14px; bottom: 14px; max-width: 360px; padding: 8px 12px; background: #333; color: #fff; border-radius: 4px; font-size: 12px; box-shadow: 0 4px 14px rgba(0,0,0,.3); z-index: 100; }
  .toast.error { background: #b02a2a; }
</style>
</head>
<body class="mode-${initialMode}">
  <header class="toolbar">
    <span class="title" id="banner">${escapeHtml(options.title)}</span>
    <div class="mode-switch" role="tablist">
      ${modeButtons}
    </div>
    <span class="hint" id="hint">${escapeHtml(options.hint)}</span>
  </header>
  <div class="notice" id="notice" style="display:${options.notice ? 'block' : 'none'}">${escapeHtml(options.notice ?? '')}</div>
  <main class="main">
    <aside class="panel toolbox" id="toolbox">
      <h3>${escapeHtml(labels.toolbox)}</h3>
      ${toolboxHtml}
    </aside>
    <section class="workspace">
      <div id="designer-view">
        <div class="window designer-window">
          <div class="titlebar">
            <span class="dot"></span>
            <span class="caption" id="designer-caption">${escapeHtml(caption)}</span>
            <span class="close">✕</span>
          </div>
          <div class="stage designer-stage" id="designer-stage" style="width:${stageWidth}px;height:${stageHeight}px"></div>
        </div>
      </div>
      <div id="preview-view" hidden>
        <div class="window">
          <div class="titlebar">
            <span class="dot"></span>
            <span class="caption" id="preview-caption">${escapeHtml(caption)}</span>
            <span class="close">✕</span>
          </div>
          <div class="stage" id="preview-stage" style="width:${stageWidth}px;height:${stageHeight}px">${body}</div>
        </div>
      </div>
      <div id="vbe-view" hidden>
        <div class="vbe-pane">
          <div class="vbe-controls">
            <label><input type="checkbox" id="vbe-live" checked> ${escapeHtml(labels.vbeLive)}</label>
            <button type="button" id="vbe-pause">${escapeHtml(labels.vbePause)}</button>
            <button type="button" id="vbe-refresh">${escapeHtml(labels.vbeRefresh)}</button>
            <button type="button" id="vbe-dock">${escapeHtml(labels.vbeDockBeside)}</button>
            <button type="button" id="vbe-popout">${escapeHtml(labels.vbePopout)}</button>
            <button type="button" id="vbe-focus">${escapeHtml(labels.vbeFocusDock)}</button>
            <button type="button" id="vbe-code">${escapeHtml(labels.vbeShowCodeWindow)}</button>
            <span class="badge off" id="vbe-state">未连接</span>
            <span class="vbe-stats" id="vbe-stats" aria-live="polite">
              <span class="stat" id="vbe-fps">FPS --</span>
              <span class="stat" id="vbe-timestamp">--:--:--</span>
            </span>
          </div>
          <div class="vbe-frame-wrap">
            <img id="vbe-frame" alt="${vbeTitle}" title="单击前置原生 VBE 设计器，双击打开 VBE 代码窗口" ${initialFrameUrl ? `src="${escapeHtml(initialFrameUrl)}"` : 'style="display:none"'}>
            <div class="offline" id="vbe-offline">
              <p>${escapeHtml(labels.vbeOffline)}</p>
              <p class="muted">${escapeHtml(labels.vbeOfflineHint)}</p>
              <button type="button" id="vbe-connect">${escapeHtml(labels.vbeConnect)}</button>
            </div>
          </div>
        </div>
      </div>
    </section>
    <aside class="panel inspector" id="inspector">
      <h3>${escapeHtml(labels.inspector)}</h3>
      <div class="selected-name" id="selected-name">__FORM__</div>
      <div class="field"><label for="prop-Name">Name</label><input id="prop-Name" data-prop="Name" type="text" disabled></div>
      <div class="field"><label for="prop-Caption">Caption</label><input id="prop-Caption" data-prop="Caption" type="text"></div>
      <div class="field"><label for="prop-Text">Text</label><input id="prop-Text" data-prop="Text" type="text"></div>
      <div class="field"><label for="prop-Left">Left</label><input id="prop-Left" data-prop="Left" type="number"></div>
      <div class="field"><label for="prop-Top">Top</label><input id="prop-Top" data-prop="Top" type="number"></div>
      <div class="field"><label for="prop-Width">Width</label><input id="prop-Width" data-prop="Width" type="number"></div>
      <div class="field"><label for="prop-Height">Height</label><input id="prop-Height" data-prop="Height" type="number"></div>
      <div class="field"><label for="prop-Visible">Visible</label><select id="prop-Visible" data-prop="Visible"><option value="True">True</option><option value="False">False</option></select></div>
      <div class="field"><label for="prop-Enabled">Enabled</label><select id="prop-Enabled" data-prop="Enabled"><option value="True">True</option><option value="False">False</option></select></div>
      <div class="field"><label for="prop-TabIndex">TabIndex</label><input id="prop-TabIndex" data-prop="TabIndex" type="number"></div>
      <div class="field"><label for="prop-BackColor">BackColor</label><input id="prop-BackColor" data-prop="BackColor" type="text"></div>
      <div class="field"><label for="prop-ForeColor">ForeColor</label><input id="prop-ForeColor" data-prop="ForeColor" type="text"></div>
      <button type="button" class="danger" id="delete-control">${escapeHtml(labels.deleteControl)}</button>
    </aside>
  </main>
<script nonce="${escapeHtml(options.nonce)}">
(function () {
  var initial = ${initialJson};
  var vscodeApi = (typeof acquireVsCodeApi === 'function') ? acquireVsCodeApi() : { postMessage: function () {} };
  function post(message) { vscodeApi.postMessage(message); }
  function el(id) { return document.getElementById(id); }
  function make(tag, className, text) {
    var node = document.createElement(tag);
    if (className) { node.className = className; }
    if (text !== undefined && text !== null) { node.textContent = String(text); }
    return node;
  }
  var SYSTEM_COLORS = { 2: '#99b4d1', 5: '#ffffff', 8: '#000000', 9: '#6d6d6d', 13: '#0078d7', 14: '#ffffff', 15: '#f0f0f0', 16: '#a0a0a0', 18: '#000000' };
  var DEFAULT_SIZES = {
    CommandButton: { w: 1800, h: 480 }, Label: { w: 2400, h: 320 }, TextBox: { w: 2400, h: 400 },
    ComboBox: { w: 2400, h: 400 }, ListBox: { w: 2400, h: 1200 }, CheckBox: { w: 2000, h: 360 },
    OptionButton: { w: 2000, h: 360 }, Frame: { w: 3000, h: 1600 }, Image: { w: 2400, h: 1600 },
    ScrollBar: { w: 240, h: 1200 }, SpinButton: { w: 240, h: 480 }
  };
  var TYPE_PREFIX = {
    CommandButton: 'CommandButton', Label: 'Label', TextBox: 'TextBox', CheckBox: 'CheckBox',
    OptionButton: 'OptionButton', ComboBox: 'ComboBox', ListBox: 'ListBox', Frame: 'Frame',
    Image: 'Image', ScrollBar: 'ScrollBar', SpinButton: 'SpinButton'
  };
  var state = {
    mode: initial.mode || 'designer',
    model: initial.model || {},
    selected: '__FORM__',
    tool: 'pointer',
    dragTool: null,
    liveVbe: true,
    vbeConnected: !!initial.vbeConnected,
    vbeFps: 0,
    vbeLastCaptureAt: 0,
    suppressClick: false
  };

  function parseNumber(value, fallback) {
    if (value === undefined || value === null || value === '') { return fallback; }
    if (typeof value === 'number') { return isFinite(value) ? value : fallback; }
    var text = String(value).trim();
    if (!text) { return fallback; }
    var hex = /^&H([0-9A-Fa-f]+)&?$/.exec(text);
    if (hex) { return parseInt(hex[1], 16); }
    var parsed = Number(text);
    return isFinite(parsed) ? parsed : fallback;
  }
  function prop(control, name) {
    if (!control || !control.properties) { return undefined; }
    if (control.properties[name] !== undefined) { return control.properties[name]; }
    var lower = name.toLowerCase();
    var keys = Object.keys(control.properties);
    for (var i = 0; i < keys.length; i += 1) {
      if (keys[i].toLowerCase() === lower) { return control.properties[keys[i]]; }
    }
    return undefined;
  }
  function isTrueText(value) {
    if (value === true) { return true; }
    if (value === false || value === undefined || value === null) { return false; }
    var text = String(value).trim().toLowerCase();
    return text === 'true' || text === '-1' || text === '1';
  }
  function captionText(control) {
    var raw = prop(control, 'Caption');
    if (raw === undefined || raw === null) { return ''; }
    var placeholder = String.fromCharCode(0);
    return String(raw).split('&&').join(placeholder).split('&').join('').split(placeholder).join('&');
  }
  function oleColor(value, fallback) {
    if (value === undefined || value === null || value === '') { return fallback; }
    var parsed = parseNumber(value, NaN);
    if (!isFinite(parsed)) { return fallback; }
    var unsigned = parsed >>> 0;
    if (((unsigned & 0xff000000) >>> 0) === 0x80000000) {
      return SYSTEM_COLORS[unsigned & 0xff] || fallback;
    }
    return 'rgb(' + (unsigned & 0xff) + ', ' + ((unsigned >>> 8) & 0xff) + ', ' + ((unsigned >>> 16) & 0xff) + ')';
  }
  function twipsToPx(value) { return Math.round(value / 15); }
  function root() { return state.model ? state.model.root : undefined; }
  function rootSize() {
    var r = root();
    var width = r ? parseNumber(prop(r, 'ClientWidth') !== undefined ? prop(r, 'ClientWidth') : prop(r, 'Width'), 0) : 0;
    var height = r ? parseNumber(prop(r, 'ClientHeight') !== undefined ? prop(r, 'ClientHeight') : prop(r, 'Height'), 0) : 0;
    if (width <= 0) { width = 4560; }
    if (height <= 0) { height = 3015; }
    return { width: width, height: height };
  }
  function findNode(node, name) {
    if (!node || !node.children) { return null; }
    for (var i = 0; i < node.children.length; i += 1) {
      var child = node.children[i];
      if (child.name === name) { return child; }
      var found = findNode(child, name);
      if (found) { return found; }
    }
    return null;
  }
  function findParentList(node, name) {
    if (!node || !node.children) { return null; }
    for (var i = 0; i < node.children.length; i += 1) {
      if (node.children[i].name === name) { return { list: node.children, index: i }; }
    }
    for (var j = 0; j < node.children.length; j += 1) {
      var found = findParentList(node.children[j], name);
      if (found) { return found; }
    }
    return null;
  }
  function selectedControl() {
    if (!root()) { return undefined; }
    if (state.selected === '__FORM__') { return root(); }
    return findNode(root(), state.selected) || undefined;
  }
  function findStageElement(name) {
    var stage = el('designer-stage');
    if (!stage) { return null; }
    var nodes = stage.querySelectorAll('[data-name]');
    for (var i = 0; i < nodes.length; i += 1) {
      if (nodes[i].getAttribute('data-name') === name) { return nodes[i]; }
    }
    return null;
  }

  function renderControl(control) {
    var wrap = make('div', 'control');
    wrap.setAttribute('data-name', control.name || '');
    var left = parseNumber(prop(control, 'Left'), 0);
    var top = parseNumber(prop(control, 'Top'), 0);
    var width = parseNumber(prop(control, 'Width'), 0);
    var height = parseNumber(prop(control, 'Height'), 0);
    wrap.style.left = twipsToPx(left) + 'px';
    wrap.style.top = twipsToPx(top) + 'px';
    if (width > 0) { wrap.style.width = twipsToPx(width) + 'px'; }
    if (height > 0) { wrap.style.height = twipsToPx(height) + 'px'; }
    var visible = prop(control, 'Visible');
    if (visible !== undefined && !isTrueText(visible)) { wrap.style.display = 'none'; }
    var enabled = prop(control, 'Enabled');
    var disabled = enabled !== undefined && !isTrueText(enabled);
    var fg = oleColor(prop(control, 'ForeColor'), '#111111');
    var fontName = String(prop(control, 'FontName') || prop(control, 'Font.Name') || 'Tahoma');
    var fontSize = parseNumber(prop(control, 'FontSize') !== undefined ? prop(control, 'FontSize') : prop(control, 'Font.Size'), 9);
    var boldValue = prop(control, 'FontBold');
    var bold = boldValue !== undefined ? isTrueText(boldValue) : parseNumber(prop(control, 'Font.Weight'), 400) >= 700;
    var italicValue = prop(control, 'FontItalic') !== undefined ? prop(control, 'FontItalic') : prop(control, 'Font.Italic');
    wrap.style.color = fg;
    wrap.style.fontFamily = fontName + ',Tahoma,sans-serif';
    wrap.style.fontSize = Math.max(6, Math.round(fontSize * (96 / 72))) + 'px';
    wrap.style.fontWeight = bold ? '700' : '400';
    wrap.style.fontStyle = isTrueText(italicValue) ? 'italic' : 'normal';
    var type = control.type || 'Unknown';
    var caption = captionText(control);

    if (type === 'CommandButton' || type === 'ToggleButton') {
      wrap.className += ' vba-button';
      var pressed = type === 'ToggleButton' && isTrueText(prop(control, 'Value'));
      if (pressed) { wrap.className += ' pressed'; }
      if (disabled) { wrap.style.opacity = '0.65'; }
      wrap.style.background = oleColor(prop(control, 'BackColor'), pressed ? '#d6d6d6' : '#f0f0f0');
      wrap.appendChild(make('span', '', caption));
    } else if (type === 'Label') {
      wrap.className += ' vba-label';
      wrap.style.background = oleColor(prop(control, 'BackColor'), 'transparent');
      wrap.style.textAlign = parseNumber(prop(control, 'Alignment'), 0) === 1 ? 'right' : parseNumber(prop(control, 'Alignment'), 0) === 2 ? 'center' : 'left';
      wrap.appendChild(make('span', '', caption));
    } else if (type === 'TextBox') {
      wrap.className += ' vba-textbox';
      wrap.style.background = oleColor(prop(control, 'BackColor'), '#ffffff');
      var textValue = prop(control, 'Text') !== undefined ? prop(control, 'Text') : prop(control, 'Value');
      wrap.appendChild(make('span', '', textValue === undefined ? '' : textValue));
    } else if (type === 'ComboBox') {
      wrap.className += ' vba-combobox';
      wrap.style.background = oleColor(prop(control, 'BackColor'), '#ffffff');
      var comboText = prop(control, 'Text') !== undefined ? prop(control, 'Text') : prop(control, 'Value');
      wrap.appendChild(make('span', 'grow', comboText === undefined ? '' : comboText));
      wrap.appendChild(make('span', 'arrow', '▾'));
    } else if (type === 'ListBox') {
      wrap.className += ' vba-listbox';
      wrap.style.background = oleColor(prop(control, 'BackColor'), '#ffffff');
      wrap.appendChild(make('div', 'row'));
      wrap.appendChild(make('div', 'row'));
      wrap.appendChild(make('div', 'row'));
    } else if (type === 'CheckBox') {
      wrap.className += ' vba-check';
      wrap.style.background = oleColor(prop(control, 'BackColor'), 'transparent');
      wrap.appendChild(make('span', 'mark', isTrueText(prop(control, 'Value')) ? '✓' : ''));
      wrap.appendChild(make('span', 'grow', caption));
    } else if (type === 'OptionButton') {
      wrap.className += ' vba-option';
      wrap.style.background = oleColor(prop(control, 'BackColor'), 'transparent');
      wrap.appendChild(make('span', 'mark', isTrueText(prop(control, 'Value')) ? '●' : ''));
      wrap.appendChild(make('span', 'grow', caption));
    } else if (type === 'ScrollBar') {
      var vertical = height >= width;
      wrap.className += ' vba-scroll ' + (vertical ? 'vertical' : 'horizontal');
      wrap.style.background = oleColor(prop(control, 'BackColor'), '#e9e9e9');
      wrap.appendChild(make('div', 'thumb'));
    } else if (type === 'SpinButton') {
      wrap.className += ' vba-spin';
      wrap.style.background = oleColor(prop(control, 'BackColor'), '#f0f0f0');
      wrap.appendChild(make('div', 'up', '▴'));
      wrap.appendChild(make('div', 'down', '▾'));
    } else if (type === 'Image') {
      wrap.className += ' vba-image';
      wrap.appendChild(make('span', '', 'Image'));
    } else if (type === 'Line') {
      wrap.className += ' vba-line';
      wrap.style.background = '#7a7a7a';
    } else if (type === 'Frame' || type === 'TabStrip' || type === 'MultiPage') {
      var tabs = type !== 'Frame';
      wrap.className += ' vba-container' + (tabs ? ' tabs' : '');
      wrap.style.background = oleColor(prop(control, 'BackColor'), '#f0f0f0');
      var header = make('div', tabs ? 'vba-tab' : 'vba-frame-caption', caption || '');
      wrap.appendChild(header);
      var client = make('div', 'vba-client');
      if (control.children && control.children.length) {
        for (var ci = 0; ci < control.children.length; ci += 1) { client.appendChild(renderControl(control.children[ci])); }
      }
      wrap.appendChild(client);
    } else {
      wrap.className += ' vba-unknown';
      wrap.style.border = '1px dashed #999';
      wrap.appendChild(make('span', '', type));
    }

    wrap.addEventListener('pointerdown', function (ev) {
      if (state.tool !== 'pointer') { return; }
      if (ev.button !== 0) { return; }
      ev.stopPropagation();
      startMove(ev, control, wrap);
    });
    wrap.addEventListener('dblclick', function (ev) {
      ev.stopPropagation();
      selectControl(control.name);
      openEventFor(control);
    });
    return wrap;
  }

  function renderStage() {
    var stage = el('designer-stage');
    if (!stage) { return; }
    var r = root();
    var size = rootSize();
    stage.style.width = twipsToPx(size.width) + 'px';
    stage.style.height = twipsToPx(size.height) + 'px';
    stage.innerHTML = '';
    var captionEl = el('designer-caption');
    if (captionEl) { captionEl.textContent = r ? (captionText(r) || r.name) : initial.title; }
    if (r && r.children) {
      for (var i = 0; i < r.children.length; i += 1) { stage.appendChild(renderControl(r.children[i])); }
    }
    renderSelectionOverlay();
  }

  function renderSelectionOverlay() {
    var stage = el('designer-stage');
    if (!stage) { return; }
    var old = el('selection-box');
    if (old && old.parentNode) { old.parentNode.removeChild(old); }
    if (!root()) { return; }
    if (state.selected === '__FORM__') {
      stage.classList.add('form-selected');
      return;
    }
    stage.classList.remove('form-selected');
    if (!findNode(root(), state.selected)) { state.selected = '__FORM__'; stage.classList.add('form-selected'); return; }
    var nodeEl = findStageElement(state.selected);
    if (!nodeEl) { return; }
    var box = make('div', 'selection-box');
    box.id = 'selection-box';
    stage.appendChild(box);
    positionSelectionBox(nodeEl, box);
    var directions = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'];
    for (var i = 0; i < directions.length; i += 1) {
      var dir = directions[i];
      (function (direction) {
        var handle = make('div', 'handle h-' + direction);
        handle.setAttribute('data-dir', direction);
        handle.addEventListener('pointerdown', function (ev) { startResize(ev, direction); });
        box.appendChild(handle);
      })(dir);
    }
  }
  function positionSelectionBox(nodeEl, box) {
    var stage = el('designer-stage');
    if (!stage) { return; }
    var target = box || el('selection-box');
    if (!target) { return; }
    var stageRect = stage.getBoundingClientRect();
    var rect = nodeEl.getBoundingClientRect();
    target.style.left = (rect.left - stageRect.left) + 'px';
    target.style.top = (rect.top - stageRect.top) + 'px';
    target.style.width = rect.width + 'px';
    target.style.height = rect.height + 'px';
  }
  function updateSelectionBoxFromElement(nodeEl) {
    var box = el('selection-box');
    if (box && nodeEl) { positionSelectionBox(nodeEl, box); }
  }

  function selectControl(name) {
    if (name === '__FORM__' || !findNode(root(), name)) { state.selected = '__FORM__'; }
    else { state.selected = name; }
    renderSelectionOverlay();
    syncInspector();
  }

  function applyPatch(controlName, patch) {
    var target = controlName === '__FORM__' ? root() : findNode(root(), controlName);
    if (!target) { return; }
    target.properties = target.properties || {};
    var keys = Object.keys(patch);
    for (var i = 0; i < keys.length; i += 1) {
      target.properties[keys[i]] = String(patch[keys[i]]);
    }
    renderStage();
    syncInspector();
    post({ type: 'updateControl', controlName: controlName, patch: patch });
  }

  function startMove(ev, control, nodeEl) {
    selectControl(control.name);
    var startX = ev.clientX;
    var startY = ev.clientY;
    var left0 = parseNumber(prop(control, 'Left'), 0);
    var top0 = parseNumber(prop(control, 'Top'), 0);
    var moved = false;
    var nextLeft = left0;
    var nextTop = top0;
    function onMove(moveEvent) {
      var dx = Math.round((moveEvent.clientX - startX) * 15);
      var dy = Math.round((moveEvent.clientY - startY) * 15);
      if (dx !== 0 || dy !== 0) { moved = true; }
      nextLeft = left0 + dx;
      nextTop = top0 + dy;
      nodeEl.style.left = twipsToPx(nextLeft) + 'px';
      nodeEl.style.top = twipsToPx(nextTop) + 'px';
      updateSelectionBoxFromElement(nodeEl);
    }
    function onUp() {
      document.removeEventListener('pointermove', onMove);
      document.removeEventListener('pointerup', onUp);
      state.suppressClick = true;
      window.setTimeout(function () { state.suppressClick = false; }, 0);
      if (moved) { applyPatch(control.name, { Left: nextLeft, Top: nextTop }); }
    }
    document.addEventListener('pointermove', onMove);
    document.addEventListener('pointerup', onUp);
  }

  function startResize(ev, direction) {
    ev.preventDefault();
    ev.stopPropagation();
    if (state.selected === '__FORM__') { return; }
    var control = selectedControl();
    if (!control) { return; }
    var nodeEl = findStageElement(state.selected);
    if (!nodeEl) { return; }
    var startX = ev.clientX;
    var startY = ev.clientY;
    var left0 = parseNumber(prop(control, 'Left'), 0);
    var top0 = parseNumber(prop(control, 'Top'), 0);
    var width0 = parseNumber(prop(control, 'Width'), 0);
    var height0 = parseNumber(prop(control, 'Height'), 0);
    var next = { left: left0, top: top0, width: width0, height: height0 };
    function onMove(moveEvent) {
      var dx = Math.round((moveEvent.clientX - startX) * 15);
      var dy = Math.round((moveEvent.clientY - startY) * 15);
      next = { left: left0, top: top0, width: width0, height: height0 };
      if (direction.indexOf('e') >= 0) { next.width = Math.max(60, width0 + dx); }
      if (direction.indexOf('s') >= 0) { next.height = Math.max(60, height0 + dy); }
      if (direction.indexOf('w') >= 0) {
        var newWidth = Math.max(60, width0 - dx);
        next.left = left0 + (width0 - newWidth);
        next.width = newWidth;
      }
      if (direction.indexOf('n') >= 0) {
        var newHeight = Math.max(60, height0 - dy);
        next.top = top0 + (height0 - newHeight);
        next.height = newHeight;
      }
      nodeEl.style.left = twipsToPx(next.left) + 'px';
      nodeEl.style.top = twipsToPx(next.top) + 'px';
      nodeEl.style.width = twipsToPx(next.width) + 'px';
      nodeEl.style.height = twipsToPx(next.height) + 'px';
      updateSelectionBoxFromElement(nodeEl);
    }
    function onUp() {
      document.removeEventListener('pointermove', onMove);
      document.removeEventListener('pointerup', onUp);
      state.suppressClick = true;
      window.setTimeout(function () { state.suppressClick = false; }, 0);
      applyPatch(state.selected, { Left: next.left, Top: next.top, Width: next.width, Height: next.height });
    }
    document.addEventListener('pointermove', onMove);
    document.addEventListener('pointerup', onUp);
  }

  function defaultEventFor(control) {
    var type = control && control.type ? control.type : '';
    if (type === 'TextBox' || type === 'ComboBox' || type === 'ListBox') { return 'Change'; }
    return 'Click';
  }
  function openEventFor(control) {
    if (!control) { return; }
    post({ type: 'openEvent', controlName: control === root() ? '__FORM__' : control.name, eventName: defaultEventFor(control) });
  }

  function syncInspector() {
    var control = selectedControl();
    var isRoot = state.selected === '__FORM__';
    var nameEl = el('selected-name');
    if (nameEl) { nameEl.textContent = isRoot ? '__FORM__' : state.selected; }
    function setField(field, value) {
      var input = document.querySelector('[data-prop="' + field + '"]');
      if (input) { input.value = value === undefined || value === null ? '' : String(value); }
    }
    if (!control) {
      ['Caption', 'Text', 'Left', 'Top', 'Width', 'Height', 'TabIndex', 'BackColor', 'ForeColor'].forEach(function (f) { setField(f, ''); });
      return;
    }
    setField('Name', isRoot ? control.name : control.name);
    setField('Caption', prop(control, 'Caption') || '');
    setField('Text', prop(control, 'Text') !== undefined ? prop(control, 'Text') : '');
    setField('Left', prop(control, 'Left') || '');
    setField('Top', prop(control, 'Top') || '');
    if (isRoot) {
      setField('Width', prop(control, 'ClientWidth') !== undefined ? prop(control, 'ClientWidth') : (prop(control, 'Width') || ''));
      setField('Height', prop(control, 'ClientHeight') !== undefined ? prop(control, 'ClientHeight') : (prop(control, 'Height') || ''));
    } else {
      setField('Width', prop(control, 'Width') || '');
      setField('Height', prop(control, 'Height') || '');
    }
    var visible = prop(control, 'Visible');
    setField('Visible', visible === undefined ? 'True' : (isTrueText(visible) ? 'True' : 'False'));
    var enabled = prop(control, 'Enabled');
    setField('Enabled', enabled === undefined ? 'True' : (isTrueText(enabled) ? 'True' : 'False'));
    setField('TabIndex', prop(control, 'TabIndex') !== undefined ? prop(control, 'TabIndex') : '');
    setField('BackColor', prop(control, 'BackColor') || '');
    setField('ForeColor', prop(control, 'ForeColor') || '');
    var lockedFields = isRoot ? ['Name', 'Text', 'Left', 'Top', 'TabIndex'] : ['Name'];
    var inputs = document.querySelectorAll('[data-prop]');
    for (var i = 0; i < inputs.length; i += 1) {
      var field = inputs[i].getAttribute('data-prop');
      inputs[i].disabled = lockedFields.indexOf(field) >= 0;
    }
    var del = el('delete-control');
    if (del) { del.disabled = isRoot || !control; }
  }

  function onInspectorChange(ev) {
    var input = ev.target;
    if (!input || !input.getAttribute) { return; }
    var field = input.getAttribute('data-prop');
    if (!field || field === 'Name') { return; }
    var control = selectedControl();
    if (!control) { return; }
    var isRoot = state.selected === '__FORM__';
    var raw = input.value;
    var patch = {};
    if (field === 'Visible' || field === 'Enabled') {
      patch[field] = raw === 'True' ? 'True' : 'False';
    } else if (field === 'Left' || field === 'Top' || field === 'Width' || field === 'Height' || field === 'TabIndex') {
      var num = Math.round(Number(raw));
      if (!isFinite(num)) { syncInspector(); return; }
      if (isRoot) {
        if (field === 'Width') { patch.ClientWidth = num; }
        else if (field === 'Height') { patch.ClientHeight = num; }
        else { syncInspector(); return; }
      } else {
        patch[field] = num;
      }
    } else {
      patch[field] = raw;
    }
    if (Object.keys(patch).length > 0) { applyPatch(state.selected, patch); }
  }

  function nextControlName(type) {
    var prefix = TYPE_PREFIX[type] || type;
    var max = 0;
    function scan(node) {
      if (!node || !node.children) { return; }
      for (var i = 0; i < node.children.length; i += 1) {
        var name = node.children[i].name || '';
        if (name.toLowerCase().indexOf(prefix.toLowerCase()) === 0) {
          var suffix = name.slice(prefix.length);
          if (/^[0-9]+$/.test(suffix)) { max = Math.max(max, parseInt(suffix, 10)); }
        }
        scan(node.children[i]);
      }
    }
    scan(root());
    return prefix + (max + 1);
  }
  function nextTabIndex() {
    var r = root();
    return r && r.children ? r.children.length : 0;
  }
  function addControlAt(type, xTwips, yTwips) {
    var r = root();
    if (!r) { showToast('当前 .frm 没有设计段，无法添加控件。', true); return; }
    var size = DEFAULT_SIZES[type] || { w: 1800, h: 480 };
    var name = nextControlName(type);
    var left = Math.max(0, Math.round(xTwips));
    var top = Math.max(0, Math.round(yTwips));
    var props = {
      Left: String(left), Top: String(top), Width: String(size.w), Height: String(size.h),
      Visible: 'True', Enabled: 'True', TabIndex: String(nextTabIndex())
    };
    if (type === 'CommandButton' || type === 'Label' || type === 'CheckBox' || type === 'OptionButton' || type === 'Frame') {
      props.Caption = name;
    }
    if (type === 'TextBox' || type === 'ComboBox') { props.Text = ''; }
    if (type === 'ListBox' || type === 'ComboBox') { props.BackColor = '#ffffff'; }
    r.children = r.children || [];
    r.children.push({ name: name, type: type, rawType: 'VB.' + type, properties: props, children: [] });
    state.selected = name;
    setTool('pointer');
    renderStage();
    syncInspector();
    post({ type: 'addControl', controlType: type, controlName: name, boundsTwips: { left: left, top: top, width: size.w, height: size.h } });
  }
  function stagePointToTwips(ev) {
    var stage = el('designer-stage');
    var rect = stage.getBoundingClientRect();
    return {
      x: Math.round((ev.clientX - rect.left) * 15),
      y: Math.round((ev.clientY - rect.top) * 15)
    };
  }
  function setTool(tool) {
    state.tool = tool;
    var buttons = document.querySelectorAll('.tool');
    for (var i = 0; i < buttons.length; i += 1) {
      buttons[i].classList.toggle('active', buttons[i].getAttribute('data-tool') === tool);
    }
  }
  function deleteSelected() {
    if (state.selected === '__FORM__') { return; }
    var name = state.selected;
    var loc = findParentList(root(), name);
    if (!loc) { return; }
    loc.list.splice(loc.index, 1);
    state.selected = '__FORM__';
    renderStage();
    syncInspector();
    post({ type: 'removeControl', controlName: name });
  }

  function showToast(message, isError) {
    if (!message) { return; }
    var existing = el('toast');
    if (existing && existing.parentNode) { existing.parentNode.removeChild(existing); }
    var toast = make('div', 'toast' + (isError ? ' error' : ''), message);
    toast.id = 'toast';
    document.body.appendChild(toast);
    window.setTimeout(function () {
      if (toast.parentNode) { toast.parentNode.removeChild(toast); }
    }, 3500);
  }
  function setVbeConnected(connected, message) {
    state.vbeConnected = !!connected;
    var offline = el('vbe-offline');
    var img = el('vbe-frame');
    var badge = el('vbe-state');
    if (offline) { offline.style.display = state.vbeConnected ? 'none' : 'flex'; }
    if (img) {
      var hasFrame = !!img.getAttribute('src');
      img.style.display = state.vbeConnected && hasFrame ? 'block' : 'none';
    }
    if (badge) {
      badge.textContent = state.vbeConnected ? '已连接' : '未连接';
      badge.className = 'badge ' + (state.vbeConnected ? 'ok' : 'off');
      if (message) { badge.title = message; }
    }
    if (message && !state.vbeConnected) { showToast(message, true); }
  }
  function applyMode(mode) {
    state.mode = mode;
    document.body.classList.remove('mode-designer', 'mode-vbe', 'mode-preview');
    document.body.classList.add('mode-' + mode);
    var buttons = document.querySelectorAll('.mode-btn');
    for (var i = 0; i < buttons.length; i += 1) {
      buttons[i].classList.toggle('active', buttons[i].getAttribute('data-mode') === mode);
    }
    var views = { designer: el('designer-view'), vbe: el('vbe-view'), preview: el('preview-view') };
    var keys = Object.keys(views);
    for (var j = 0; j < keys.length; j += 1) {
      if (views[keys[j]]) { views[keys[j]].hidden = keys[j] !== mode; }
    }
  }
  function setMode(mode) {
    applyMode(mode);
    post({ type: 'setMode', mode: mode });
    if (mode === 'vbe' && state.vbeConnected) { post({ type: 'vbeRefresh' }); }
  }
  function safeFrameSrc(base64) {
    if (typeof base64 !== 'string') { return ''; }
    var cleaned = base64.replace(/\\s+/g, '');
    if (!cleaned || !/^[A-Za-z0-9+/=]+$/.test(cleaned)) { return ''; }
    return 'data:image/png;base64,' + cleaned;
  }
  function formatClock(timestamp) {
    var date = new Date(timestamp);
    if (isNaN(date.getTime())) { return '--:--:--'; }
    function pad(value) { return (value < 10 ? '0' : '') + value; }
    return pad(date.getHours()) + ':' + pad(date.getMinutes()) + ':' + pad(date.getSeconds());
  }
  function updateVbeStats(info) {
    if (info && typeof info.capturedAt === 'number' && isFinite(info.capturedAt)) {
      state.vbeLastCaptureAt = info.capturedAt;
    }
    if (info && typeof info.fps === 'number' && isFinite(info.fps) && info.fps >= 0) {
      state.vbeFps = info.fps;
    }
    var fpsEl = el('vbe-fps');
    if (fpsEl) {
      fpsEl.textContent = state.vbeFps > 0 ? 'FPS ' + state.vbeFps.toFixed(1) : 'FPS --';
    }
    var tsEl = el('vbe-timestamp');
    if (tsEl) {
      tsEl.textContent = state.vbeLastCaptureAt > 0 ? formatClock(state.vbeLastCaptureAt) : '--:--:--';
      if (state.vbeLastCaptureAt > 0) {
        tsEl.title = new Date(state.vbeLastCaptureAt).toLocaleString();
      }
    }
  }
  function syncLiveControls() {
    var live = el('vbe-live');
    if (live) { live.checked = state.liveVbe; }
    var pause = el('vbe-pause');
    if (pause) {
      var labels = initial.vbeLabels || {};
      pause.textContent = state.liveVbe
        ? (labels.pause || '暂停实时刷新')
        : (labels.resume || '恢复实时刷新');
      pause.setAttribute('aria-pressed', state.liveVbe ? 'false' : 'true');
    }
  }
  function setLiveVbe(enabled) {
    var next = !!enabled;
    if (state.liveVbe === next) {
      syncLiveControls();
      return;
    }
    state.liveVbe = next;
    syncLiveControls();
    post({ type: 'setVbeLive', enabled: next });
  }
  function computeDockBesideBounds() {
    var screenLeft = typeof window.screenX === 'number' ? window.screenX : (window.screenLeft || 0);
    var screenTop = typeof window.screenY === 'number' ? window.screenY : (window.screenTop || 0);
    var outerWidth = window.outerWidth || window.innerWidth || 1024;
    var outerHeight = window.outerHeight || window.innerHeight || 768;
    var width = Math.max(320, Math.round(outerWidth / 2));
    var height = Math.max(240, Math.round(outerHeight * 0.85));
    return {
      x: Math.round(screenLeft + outerWidth - width),
      y: Math.round(screenTop + Math.max(0, (outerHeight - height) / 2)),
      width: width,
      height: height
    };
  }
  function currentWindowBounds() {
    return {
      x: Math.round(window.screenX || 0),
      y: Math.round(window.screenY || 0),
      width: Math.round(window.outerWidth || window.innerWidth || 1024),
      height: Math.round(window.outerHeight || window.innerHeight || 768)
    };
  }

  function init() {
    var modeButtons = document.querySelectorAll('.mode-btn');
    for (var i = 0; i < modeButtons.length; i += 1) {
      (function (button) {
        button.addEventListener('click', function () { setMode(button.getAttribute('data-mode')); });
      })(modeButtons[i]);
    }
    var toolButtons = document.querySelectorAll('.tool');
    for (var j = 0; j < toolButtons.length; j += 1) {
      (function (button) {
        button.addEventListener('click', function () { setTool(button.getAttribute('data-tool')); });
        button.addEventListener('dragstart', function (ev) {
          var tool = button.getAttribute('data-tool');
          if (!tool || tool === 'pointer') { ev.preventDefault(); return; }
          state.dragTool = tool;
          if (ev.dataTransfer) {
            ev.dataTransfer.setData('text/plain', tool);
            ev.dataTransfer.effectAllowed = 'copy';
          }
        });
      })(toolButtons[j]);
    }
    var stage = el('designer-stage');
    stage.addEventListener('click', function (ev) {
      if (state.suppressClick) { return; }
      if (ev.target && ev.target.classList && ev.target.classList.contains('handle')) { return; }
      if (state.tool !== 'pointer') {
        var point = stagePointToTwips(ev);
        addControlAt(state.tool, point.x, point.y);
        return;
      }
      if (ev.target && ev.target.closest && ev.target.closest('.control')) { return; }
      selectControl('__FORM__');
    });
    stage.addEventListener('dragover', function (ev) { ev.preventDefault(); });
    stage.addEventListener('drop', function (ev) {
      ev.preventDefault();
      var tool = state.dragTool;
      if (!tool && ev.dataTransfer) { tool = ev.dataTransfer.getData('text/plain'); }
      if (!tool || tool === 'pointer') { return; }
      var point = stagePointToTwips(ev);
      addControlAt(tool, point.x, point.y);
      state.dragTool = null;
    });
    stage.addEventListener('dblclick', function (ev) {
      if (ev.target && ev.target.closest && ev.target.closest('.control')) { return; }
      post({ type: 'openEvent', controlName: '__FORM__', eventName: 'Click' });
    });
    var propInputs = document.querySelectorAll('[data-prop]');
    for (var k = 0; k < propInputs.length; k += 1) {
      propInputs[k].addEventListener('change', onInspectorChange);
    }
    var del = el('delete-control');
    if (del) { del.addEventListener('click', deleteSelected); }
    var live = el('vbe-live');
    if (live) {
      live.checked = state.liveVbe;
      live.addEventListener('change', function () { setLiveVbe(!!live.checked); });
    }
    var pauseBtn = el('vbe-pause');
    if (pauseBtn) {
      pauseBtn.addEventListener('click', function () { setLiveVbe(!state.liveVbe); });
    }
    syncLiveControls();
    var refresh = el('vbe-refresh');
    if (refresh) { refresh.addEventListener('click', function () { post({ type: 'vbeRefresh' }); }); }
    var dockBtn = el('vbe-dock');
    if (dockBtn) {
      dockBtn.addEventListener('click', function () {
        post({ type: 'vbeFocus', action: 'dock', bounds: computeDockBesideBounds() });
      });
    }
    var popoutBtn = el('vbe-popout');
    if (popoutBtn) {
      popoutBtn.addEventListener('click', function () { post({ type: 'vbeFocus', action: 'focus' }); });
    }
    var focusBtn = el('vbe-focus');
    if (focusBtn) {
      focusBtn.addEventListener('click', function () {
        post({ type: 'vbeFocus', action: 'focusDock', bounds: currentWindowBounds() });
      });
    }
    var codeBtn = el('vbe-code');
    if (codeBtn) { codeBtn.addEventListener('click', function () { post({ type: 'vbeShowCodeWindow' }); }); }
    var connectBtn = el('vbe-connect');
    if (connectBtn) { connectBtn.addEventListener('click', function () { post({ type: 'vbeConnect' }); }); }
    var vbeCanvas = el('vbe-frame');
    if (vbeCanvas) {
      vbeCanvas.addEventListener('click', function () { post({ type: 'vbeFocus', action: 'focus' }); });
      vbeCanvas.addEventListener('dblclick', function (ev) {
        ev.preventDefault();
        post({ type: 'vbeShowCodeWindow' });
      });
    }

    window.addEventListener('message', function (event) {
      var data = event.data;
      if (!data || typeof data !== 'object') { return; }
      if (data.type === 'designerPayload' || data.type === 'render') {
        if (data.model) {
          state.model = data.model;
          if (state.selected !== '__FORM__' && !findNode(root(), state.selected)) { state.selected = '__FORM__'; }
        }
        var banner = el('banner');
        if (banner && typeof data.title === 'string') { banner.textContent = data.title; }
        var notice = el('notice');
        if (notice && typeof data.notice === 'string') {
          notice.textContent = data.notice;
          notice.style.display = data.notice ? 'block' : 'none';
        }
        if (typeof data.caption === 'string') {
          var dc = el('designer-caption');
          var pc = el('preview-caption');
          if (dc && !data.model) { dc.textContent = data.caption; }
          if (pc) { pc.textContent = data.caption; }
        }
        if (typeof data.html === 'string') {
          var previewStage = el('preview-stage');
          if (previewStage) { previewStage.innerHTML = data.html; }
        }
        if (typeof data.width === 'number' && typeof data.height === 'number') {
          var ps = el('preview-stage');
          if (ps) { ps.style.width = data.width + 'px'; ps.style.height = data.height + 'px'; }
        }
        if (typeof data.vbeConnected === 'boolean') { setVbeConnected(data.vbeConnected); }
        if (data.model) { renderStage(); syncInspector(); }
      } else if (data.type === 'vbeStatus') {
        setVbeConnected(!!data.connected, data.message);
      } else if (data.type === 'vbeFrame') {
        var frameSrc = safeFrameSrc(data.pngBase64);
        if (frameSrc) {
          var img = el('vbe-frame');
          if (img) {
            img.src = frameSrc;
            img.style.display = 'block';
          }
          updateVbeStats(data);
          setVbeConnected(true);
        }
      } else if (data.type === 'vbeError') {
        showToast(data.message || 'VBE 捕获失败', true);
      } else if (data.type === 'toast') {
        showToast(data.message || '', data.severity === 'error');
      }
    });

    applyMode(state.mode);
    var initialFrame = initial.vbeFrame;
    if (initialFrame && initialFrame.pngBase64) {
      var frameImg = el('vbe-frame');
      var initialSrc = safeFrameSrc(initialFrame.pngBase64);
      if (frameImg && initialSrc) { frameImg.src = initialSrc; }
      setVbeConnected(true);
    } else {
      setVbeConnected(state.vbeConnected);
    }
    updateVbeStats(null);
    renderStage();
    syncInspector();
    post({ type: 'ready' });
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }
})();
</script>
</body>
</html>`;
}
