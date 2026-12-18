import assert from 'node:assert/strict';
import test from 'node:test';
import type * as vscode from 'vscode';
import type { FormVbeDeps } from '../src/formPreview';
import {
  controlBold,
  controlCaption,
  controlEnabled,
  controlFontName,
  controlFontSize,
  controlItalic,
  controlVisible,
  oleColorToCss,
  parseFormDesign,
  parseNumericProperty,
} from '../src/formDesign';
import {
  addControlToFrmText,
  ensureEventHandlerInFrmText,
  removeControlFromFrmText,
  updateControlInFrmText,
  vbeSnapshotToFormDesign,
} from '../src/formDesigner';
import {
  buildDesignerPayload,
  formClientSize,
  renderFormBody,
  renderInteractiveFormPage,
} from '../src/formHtml';
import { pointsToTwips, twipsToPoints, type VbeFormDesignerSnapshot, type VbeWindowCapture } from '../src/vbe/types';

const CODE_TAIL = `Attribute VB_Name = "UserForm1"
Option Explicit

Private Sub UserForm_Initialize()
    Caption = "code must stay untouched"
    With Me.lblTitle
        .Caption = "Hi"
    End With
End Sub
`;

const FORM_LF = `VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm1 
   Caption         =   "Demo Form"
   ClientHeight    =   3000
   ClientWidth     =   4500
   BackColor       =   &H8000000F&
   Begin {D7053240-CE69-11CD-A777-00DD01143C57} CommandButton1
      Caption         =   "OK"
      Height          =   495
      Left            =   120
      Top             =   180
      Width           =   1215
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Weight          =   700
      EndProperty
   End
   Begin VB.Label Label1
      Caption         =   "Label"
      Height          =   300
      Left            =   120
      Top             =   780
      Width           =   2000
   End
End
${CODE_TAIL}`;

const FORM_CRLF = FORM_LF.replaceAll('\n', '\r\n');

function codeTail(text: string): string {
  const index = text.indexOf('Attribute VB_Name');
  return index >= 0 ? text.slice(index) : '';
}

test('updateControlInFrmText 更新已有属性、插入缺失属性且不改动 VBA 代码', () => {
  const updated = updateControlInFrmText(FORM_LF, 'CommandButton1', {
    Caption: 'Go "Now"',
    Left: 240,
    Visible: false,
    TabIndex: 3,
  });
  const design = parseFormDesign(updated);
  assert.ok(design.root);
  const button = design.root.children.find(child => child.name === 'CommandButton1')!;
  assert.equal(button.properties['Caption'], 'Go "Now"');
  assert.equal(button.properties['Left'], '240');
  assert.equal(button.properties['Visible'], 'False');
  assert.equal(button.properties['TabIndex'], '3');
  assert.equal(controlVisible(button), false);
  // 其他控件仍保留
  const label = design.root.children.find(child => child.name === 'Label1')!;
  assert.equal(controlCaption(label), 'Label');
  // 原有 BeginProperty Font 段保留
  assert.equal(button.properties['Font.Name'], 'Tahoma');
  // 代码区完全不变
  assert.equal(codeTail(updated), codeTail(FORM_LF));

  // 插入缺失属性
  const inserted = updateControlInFrmText(FORM_LF, 'Label1', {
    Enabled: true,
    BackColor: '&H0000FF&',
    Caption: 'New Title',
  });
  const design2 = parseFormDesign(inserted);
  const label2 = design2.root!.children.find(child => child.name === 'Label1')!;
  assert.equal(label2.properties['Enabled'], 'True');
  assert.equal(label2.properties['BackColor'], '&H0000FF&');
  assert.equal(label2.properties['Caption'], 'New Title');
  assert.equal(codeTail(inserted), codeTail(FORM_LF));
});

test('updateControlInFrmText 支持 __FORM__ 根窗体属性与 CRLF 保持', () => {
  const updated = updateControlInFrmText(FORM_CRLF, '__FORM__', {
    Caption: 'Renamed &Form',
    ClientWidth: 5000,
    ClientHeight: 3200,
  });
  const design = parseFormDesign(updated);
  assert.ok(design.root);
  assert.equal(design.root.properties['Caption'], 'Renamed &Form');
  assert.equal(design.root.properties['ClientWidth'], '5000');
  assert.equal(design.root.properties['ClientHeight'], '3200');
  assert.equal(controlCaption(design.root), 'Renamed Form');
  assert.equal(codeTail(updated), codeTail(FORM_CRLF));
  assert.ok(updated.includes('\r\n'));
  assert.ok(!updated.replaceAll('\r\n', '').includes('\n'));
  assert.ok(!updated.replaceAll('\r\n', '').includes('\r'));

  // 兼容直接用根属性名指定根窗体
  const viaAlias = updateControlInFrmText(FORM_LF, 'ClientWidth', { ClientWidth: 5200 });
  assert.equal(parseFormDesign(viaAlias).root!.properties['ClientWidth'], '5200');

  // 找不到控件、没有设计段时原样返回
  assert.equal(updateControlInFrmText(FORM_LF, 'NoSuchControl', { Caption: 'x' }), FORM_LF);
  const codeOnly = 'Attribute VB_Name = "UserForm1"\nPrivate Sub UserForm_Click()\nEnd Sub\n';
  assert.equal(updateControlInFrmText(codeOnly, '__FORM__', { Caption: 'x' }), codeOnly);
});

test('addControlToFrmText 为所有支持类型插入有效 Begin/End 块', () => {
  const types = [
    'CommandButton', 'Label', 'TextBox', 'CheckBox', 'OptionButton', 'ComboBox',
    'ListBox', 'Frame', 'Image', 'ScrollBar', 'SpinButton', 'TabStrip', 'MultiPage',
  ];
  let text = FORM_LF;
  const bounds = { left: 240, top: 360, width: 1800, height: 480 };
  types.forEach((type, index) => {
    const name = `${type}New${index + 1}`;
    const next = addControlToFrmText(text, type, name, { ...bounds, left: bounds.left + index * 60 });
    assert.notEqual(next, text, `added ${type}`);
    text = next;
  });
  const design = parseFormDesign(text);
  assert.ok(design.root);
  assert.equal(design.root.children.length, 2 + types.length);
  types.forEach((type, index) => {
    const name = `${type}New${index + 1}`;
    const control = design.root!.children.find(child => child.name === name);
    assert.ok(control, `found ${name}`);
    assert.equal(control!.type, type);
    assert.equal(control!.properties['Left'], String(bounds.left + index * 60));
    assert.equal(control!.properties['Top'], String(bounds.top));
    assert.equal(control!.properties['Width'], String(bounds.width));
    assert.equal(control!.properties['Height'], String(bounds.height));
  });
  assert.match(text, /Begin \{D7053240-CE69-11CD-A777-00DD01143C57\} CommandButtonNew1/);
  assert.equal(codeTail(text), codeTail(FORM_LF));

  // 重复名称不插入
  const duplicate = addControlToFrmText(text, 'Label', 'Label1', bounds);
  assert.equal(duplicate, text);
  // 没有设计段时不插入
  const codeOnly = 'Attribute VB_Name = "UserForm1"\nPrivate Sub UserForm_Click()\nEnd Sub\n';
  assert.equal(addControlToFrmText(codeOnly, 'Label', 'Label2', bounds), codeOnly);
});

test('removeControlFromFrmText 删除控件及其子控件，不删除根窗体', () => {
  const removed = removeControlFromFrmText(FORM_LF, 'CommandButton1');
  const design = parseFormDesign(removed);
  assert.ok(design.root);
  assert.equal(design.root.name, 'UserForm1');
  assert.equal(design.root.children.length, 1);
  assert.equal(design.root.children[0]!.name, 'Label1');
  assert.equal(codeTail(removed), codeTail(FORM_LF));
  assert.ok(!removed.includes('CommandButton1'));

  const nested = `VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm1 
   ClientWidth     =   4500
   ClientHeight    =   3000
   Begin {6E182020-F460-11CE-9BCD-00AA00608E01} Frame1
      Caption         =   "Frame"
      Height          =   1500
      Left            =   120
      Top             =   120
      Width           =   2600
      Begin {D7053240-CE69-11CD-A777-00DD01143C57} InnerButton
         Caption         =   "Inner"
         Height          =   400
         Left            =   120
         Top             =   240
         Width           =   1200
      End
   End
   Begin VB.Label Label1
      Caption         =   "Keep"
      Height          =   300
      Left            =   120
      Top             =   1800
      Width           =   2000
   End
End
`;
  const removedFrame = removeControlFromFrmText(nested, 'Frame1');
  const nestedDesign = parseFormDesign(removedFrame);
  assert.equal(nestedDesign.root!.children.length, 1);
  assert.equal(nestedDesign.root!.children[0]!.name, 'Label1');
  assert.ok(!removedFrame.includes('InnerButton'));

  // 根窗体、不存在控件原样返回
  assert.equal(removeControlFromFrmText(FORM_LF, 'UserForm1'), FORM_LF);
  assert.equal(removeControlFromFrmText(FORM_LF, 'Missing'), FORM_LF);
});

test('ensureEventHandlerInFrmText 追加或定位事件过程并返回函数体行号', () => {
  const appended = ensureEventHandlerInFrmText(FORM_LF, 'CommandButton1', 'Click');
  assert.ok(appended.updatedText.includes('Private Sub CommandButton1_Click()'));
  const lines = appended.updatedText.split(/\r?\n/);
  const declIndex = lines.findIndex(line => line.trim() === 'Private Sub CommandButton1_Click()');
  assert.ok(declIndex >= 0);
  assert.equal(appended.line, declIndex + 1);
  assert.equal(lines[appended.line]!.trim(), '');
  assert.equal(lines[declIndex + 2]!.trim(), 'End Sub');
  assert.equal(codeTail(appended.updatedText), `${codeTail(FORM_LF)}\nPrivate Sub CommandButton1_Click()\n\nEnd Sub\n`);

  // 再次调用保持幂等
  const second = ensureEventHandlerInFrmText(appended.updatedText, 'CommandButton1', 'Click');
  assert.equal(second.updatedText, appended.updatedText);
  assert.equal(second.line, appended.line);

  // 已存在过程（且大小写不同）时定位其函数体首行
  const existing = `${FORM_LF}
Private Sub CommandButton1_Click()
    MsgBox "clicked"
End Sub
`;
  const found = ensureEventHandlerInFrmText(existing, 'CommandButton1', 'Click');
  assert.equal(found.updatedText, existing);
  const existingLines = existing.split(/\r?\n/);
  const existingDecl = existingLines.findIndex(line => line.trim() === 'Private Sub CommandButton1_Click()');
  assert.equal(found.line, existingDecl + 1);
  assert.equal(existingLines[found.line]!.trim(), 'MsgBox "clicked"');

  // CRLF 保持
  const crlf = ensureEventHandlerInFrmText(FORM_CRLF, 'UserForm1', 'Initialize');
  assert.ok(crlf.updatedText.includes('\r\nPrivate Sub UserForm1_Initialize()\r\n'));
  assert.ok(!crlf.updatedText.replaceAll('\r\n', '').includes('\n'));
});

test('vbeSnapshotToFormDesign 将 points 快照转换为 twips FormDesign 并可统一渲染', () => {
  const snapshot: VbeFormDesignerSnapshot = {
    project: 'Book1',
    component: 'UserForm1',
    caption: 'Live &Form',
    widthPt: 300,
    heightPt: 200,
    backColor: 0x8000000f,
    foreColor: 0,
    hwnd: 1234,
    designerHash: 'abc',
    controls: [
      {
        name: 'CommandButton1',
        type: 'CommandButton',
        progId: 'MSForms.CommandButton.1',
        leftPt: 12,
        topPt: 24,
        widthPt: 60,
        heightPt: 15,
        caption: '&OK',
        visible: true,
        enabled: false,
        tabIndex: 2,
        backColor: 0x8000000f,
        foreColor: 0,
        fontName: 'Segoe UI',
        fontSize: 10,
        fontBold: true,
        fontItalic: false,
      },
      {
        name: 'TextBox1',
        type: 'Forms.TextBox.1',
        leftPt: 12,
        topPt: 60,
        widthPt: 100,
        heightPt: 20,
        text: 'hello',
        visible: false,
        enabled: true,
        tabIndex: 1,
      },
    ],
  };
  const design = vbeSnapshotToFormDesign(snapshot);
  assert.ok(design.root);
  assert.equal(design.inferred, undefined);
  assert.equal(design.root.name, 'UserForm1');
  assert.equal(design.root.type, 'UserForm');
  assert.equal(design.root.properties['Caption'], 'Live &Form');
  assert.equal(design.root.properties['ClientWidth'], String(pointsToTwips(300)));
  assert.equal(design.root.properties['ClientHeight'], String(pointsToTwips(200)));
  assert.equal(oleColorToCss(design.root.properties['BackColor'], '#000'), '#f0f0f0');
  assert.deepEqual(formClientSize(design), { width: 6000, height: 4000 });
  assert.equal(design.root.children.length, 2);

  const button = design.root.children.find(child => child.name === 'CommandButton1')!;
  assert.equal(button.type, 'CommandButton');
  assert.equal(button.properties['Left'], String(pointsToTwips(12)));
  assert.equal(button.properties['Top'], String(pointsToTwips(24)));
  assert.equal(button.properties['Width'], String(pointsToTwips(60)));
  assert.equal(button.properties['Height'], String(pointsToTwips(15)));
  assert.equal(twipsToPoints(parseNumericProperty(button.properties['Left']!, 0)), 12);
  assert.equal(controlCaption(button), 'OK');
  assert.equal(controlVisible(button), true);
  assert.equal(controlEnabled(button), false);
  assert.equal(controlFontName(button), 'Segoe UI');
  assert.equal(controlFontSize(button), 10);
  assert.equal(controlBold(button), true);
  assert.equal(controlItalic(button), false);
  assert.equal(oleColorToCss(button.properties['BackColor'], '#000'), '#f0f0f0');

  const textBox = design.root.children.find(child => child.name === 'TextBox1')!;
  assert.equal(textBox.type, 'TextBox');
  assert.equal(controlVisible(textBox), false);
  assert.equal(textBox.properties['Text'], 'hello');

  const body = renderFormBody(design, 'empty');
  assert.match(body, /vba-button/);
  assert.match(body, /vba-textbox/);
  assert.match(body, /OK/);
  assert.match(body, /hello/);
});

test('renderInteractiveFormPage 含三模式工具栏、严格 CSP 与转义', () => {
  const design = parseFormDesign(FORM_LF);
  const payload = buildDesignerPayload(design, 'Form preview: UserForm1.frm', 'no design', 'notice', {
    formName: 'UserForm1',
    vbeConnected: false,
  });
  assert.equal(payload.caption, 'Demo Form');
  assert.ok(payload.width > 0 && payload.height > 0);
  assert.ok(payload.model.root);

  const hostile = '<img src=x onerror=alert(1)>';
  const model = parseFormDesign(`VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm1
   Caption         =   "Safe"
   ClientWidth     =   3000
   ClientHeight    =   2000
   Begin VB.Label Label1
      Caption         =   "${hostile}"
      Left            =   120
      Top             =   120
      Width           =   1200
      Height          =   300
   End
End
`);
  const page = renderInteractiveFormPage(model, {
    nonce: 'nonce123',
    title: `Form </title><script>alert(1)</script>`,
    hint: 'hint',
    emptyText: 'empty',
    notice: hostile,
  });
  assert.match(page, /default-src 'none'; style-src 'unsafe-inline'; script-src 'nonce-nonce123'; img-src data:;/);
  assert.match(page, /设计器/);
  assert.match(page, /VBE 原生界面/);
  assert.match(page, /只读预览/);
  assert.match(page, /data-tool="CommandButton"/);
  assert.match(page, /data-prop="TabIndex"/);
  assert.match(page, /前置\/贴靠原生 VBE 窗口/);
  assert.match(page, /打开 VBE 代码窗口/);
  assert.match(page, /连接 VBE/);
  assert.match(page, /id="vbe-dock"/);
  assert.match(page, /贴靠到编辑器旁 \(Dock Beside\)/);
  assert.match(page, /id="vbe-popout"/);
  assert.match(page, /弹出\/前置原生 VBE 窗口/);
  assert.match(page, /id="vbe-pause"/);
  assert.match(page, /暂停实时刷新/);
  assert.match(page, /恢复实时刷新/);
  assert.match(page, /id="vbe-fps"/);
  assert.match(page, /id="vbe-timestamp"/);
  assert.match(page, /id="vbe-frame"/);
  assert.match(page, /computeDockBesideBounds/);
  assert.match(page, /safeFrameSrc/);
  assert.match(page, /capturedAt/);
  assert.match(page, /type: 'vbeShowCodeWindow'/);
  assert.match(page, /h-nw/);
  assert.ok(!page.includes(hostile), 'raw hostile markup must be escaped');
  assert.ok(page.includes('&lt;img src=x onerror=alert(1)&gt;'));
  assert.ok(!page.includes('</title><script>alert(1)</script>'));
  assert.ok(page.includes('\\u003c/title\\u003e\\u003cscript\\u003e'));

  const customLabelsPage = renderInteractiveFormPage(model, {
    nonce: 'nonce456',
    title: 'Labels',
    hint: 'hint',
    emptyText: 'empty',
    labels: {
      vbeDockBeside: '<img src=x onerror=alert(1)>',
      vbePause: '</script><script>alert(2)</script>',
    },
  });
  assert.ok(!customLabelsPage.includes('<img src=x onerror=alert(1)>'));
  assert.ok(customLabelsPage.includes('&lt;img src=x onerror=alert(1)&gt;'));
  assert.ok(!customLabelsPage.includes('</script><script>alert(2)</script>'));
  assert.ok(customLabelsPage.includes('\\u003c/script\\u003e\\u003cscript\\u003ealert(2)'));
});

/* -------------------------------------------------------------------------- */
/* FormPreviewManager（以最小 vscode 假模块加载）                              */
/* -------------------------------------------------------------------------- */

interface FakePanel {
  title: string;
  visible: boolean;
  posted: unknown[];
  webview: {
    html: string;
    onDidReceiveMessage(listener: (message: unknown) => void): { dispose(): void };
    postMessage(message: unknown): Promise<boolean>;
  };
  _dispatch(message: unknown): void;
  onDidDispose(listener: () => void): { dispose(): void };
  onDidChangeViewState(listener: () => void): { dispose(): void };
  dispose(): void;
  reveal(): void;
}

interface FakeVscode {
  api: Record<string, unknown>;
  panels: FakePanel[];
}

function createFakeVscode(): FakeVscode {
  const panels: FakePanel[] = [];
  const noopDisposable = () => ({ dispose: () => undefined });
  const fakeUri = (text: string): Record<string, unknown> => {
    const colon = text.indexOf(':');
    const scheme = colon > 0 ? text.slice(0, colon) : '';
    let path = text;
    try { path = decodeURIComponent(new URL(text).pathname); } catch { /* keep raw */ }
    return {
      scheme,
      authority: '',
      path,
      query: '',
      fragment: '',
      fsPath: text,
      toString: () => text,
      with: () => fakeUri(text),
    };
  };
  const api: Record<string, unknown> = {
    ViewColumn: { Beside: 2 },
    window: {
      activeTextEditor: undefined,
      createWebviewPanel: (_viewType: string, title: string) => {
        let messageListener: ((message: unknown) => void) | undefined;
        let disposeListener: (() => void) | undefined;
        const panel: FakePanel = {
          title,
          visible: true,
          posted: [],
          webview: {
            html: '',
            onDidReceiveMessage: listener => { messageListener = listener; return noopDisposable(); },
            postMessage: message => { panel.posted.push(message); return Promise.resolve(true); },
          },
          _dispatch: message => { messageListener?.(message); },
          onDidDispose: listener => { disposeListener = listener; return noopDisposable(); },
          onDidChangeViewState: () => noopDisposable(),
          dispose: () => { panel.visible = false; disposeListener?.(); },
          reveal: () => undefined,
        };
        panels.push(panel);
        return panel;
      },
      showWarningMessage: async () => undefined,
      showErrorMessage: async () => undefined,
      showInformationMessage: async () => undefined,
      showTextDocument: async () => undefined,
    },
    workspace: {
      textDocuments: [],
      openTextDocument: async () => { throw new Error('not used in this test'); },
      getWorkspaceFolder: () => undefined,
      onDidChangeTextDocument: () => noopDisposable(),
      onDidCloseTextDocument: () => noopDisposable(),
      onDidChangeConfiguration: () => noopDisposable(),
    },
    commands: { registerCommand: () => noopDisposable() },
    Uri: { parse: (text: string) => fakeUri(text), file: (text: string) => fakeUri(text) },
    CancellationError: class CancellationError extends Error {},
    Position: class Position {},
    Range: class Range {},
    Selection: class Selection {},
    WorkspaceEdit: class WorkspaceEdit {},
    TextEditorRevealType: { InCenterIfOutsideViewport: 1 },
  };
  return { api, panels };
}

type NodeModuleLoader = {
  _load: (request: string, parent: unknown, isMain: boolean) => unknown;
};

const fakeVscode = createFakeVscode();
const nodeModule = require('node:module') as NodeModuleLoader;
const originalModuleLoad = nodeModule._load;
nodeModule._load = function (request: string, parent: unknown, isMain: boolean): unknown {
  if (request === 'vscode') { return fakeVscode.api; }
  return originalModuleLoad.call(nodeModule, request, parent, isMain);
};

function loadFormPreview(): typeof import('../src/formPreview') {
  return require('../src/formPreview') as typeof import('../src/formPreview');
}

function sleep(ms: number): Promise<void> {
  return new Promise(resolve => setTimeout(resolve, ms));
}

async function waitFor(predicate: () => boolean, timeoutMs = 1500): Promise<void> {
  const start = Date.now();
  while (!predicate()) {
    if (Date.now() - start > timeoutMs) { throw new Error('timed out waiting for condition'); }
    await sleep(5);
  }
}

function frameMessages(panel: FakePanel): Array<Record<string, unknown>> {
  return panel.posted.filter((message): message is Record<string, unknown> =>
    !!message && typeof message === 'object' && (message as { type?: unknown }).type === 'vbeFrame');
}

function fakeVbeUri(text: string): vscode.Uri {
  return {
    scheme: 'vbe',
    authority: '',
    path: text,
    query: '',
    fragment: '',
    fsPath: text,
    toString: () => text,
    with: () => fakeVbeUri(text),
  } as unknown as vscode.Uri;
}

test('FormPreviewManager 串行捕获：慢速传输不并发调用、不乱序投递且 dispose 后停止', async () => {
  const formPreview = loadFormPreview();
  const captureCalls: Array<{ target: string; project?: string; component?: string }> = [];
  const pending: Array<(capture: VbeWindowCapture) => void> = [];
  const deps: FormVbeDeps = {
    pollIntervalMs: 20,
    isConnected: () => true,
    getFormDesigner: async () => ({
      project: 'Book1',
      component: 'UserForm1',
      caption: 'Demo',
      widthPt: 300,
      heightPt: 200,
      designerHash: 'hash-1',
      controls: [],
    }),
    captureVbeWindow: (target, project, component) => {
      captureCalls.push({ target, project, component });
      return new Promise<VbeWindowCapture>(resolve => { pending.push(resolve); });
    },
  };
  const manager = new formPreview.FormPreviewManager(deps);
  try {
    await manager.show(fakeVbeUri('vbe:/Book1/UserForm1.frm'));
    const panel = fakeVscode.panels[fakeVscode.panels.length - 1]!;
    panel._dispatch({ type: 'setMode', mode: 'vbe' });
    await waitFor(() => captureCalls.length === 1);
    await sleep(80);
    assert.equal(captureCalls.length, 1, '慢速捕获期间不得因轮询/刷新并发调用 captureVbeWindow');
    panel._dispatch({ type: 'vbeRefresh' });
    panel._dispatch({ type: 'vbeRefresh' });
    await sleep(30);
    assert.equal(captureCalls.length, 1, '手动刷新不得绕过 in-flight guard');

    pending[0]!({ target: 'designer', hwnd: 1, title: 'VBE-1', width: 100, height: 80, pngBase64: 'AAAA' });
    await waitFor(() => frameMessages(panel).length === 1);
    await waitFor(() => captureCalls.length === 2);
    await sleep(100);
    assert.equal(captureCalls.length, 2, '前一次捕获未完成时不得启动下一次轮询');
    assert.equal(frameMessages(panel).length, 1, '未完成捕获不得投递旧帧');

    pending[1]!({ target: 'designer', hwnd: 1, title: 'VBE-2', width: 100, height: 80, pngBase64: 'BBBB' });
    await waitFor(() => frameMessages(panel).length === 2);
    const frames = frameMessages(panel);
    assert.deepEqual(frames.map(frame => frame.pngBase64), ['AAAA', 'BBBB']);
    assert.equal(typeof frames[1]!.capturedAt, 'number');
    assert.equal(typeof frames[1]!.fps, 'number');
    assert.equal(typeof frames[1]!.intervalMs, 'number');
    assert.ok((frames[1]!.capturedAt as number) >= (frames[0]!.capturedAt as number));

    await waitFor(() => captureCalls.length === 3);
    manager.dispose();
    await sleep(70);
    assert.equal(captureCalls.length, 3, 'dispose 后不得安排新的捕获');
    pending[2]!({ target: 'designer', hwnd: 1, title: 'VBE-3', width: 100, height: 80, pngBase64: 'CCCC' });
    await sleep(40);
    assert.equal(frameMessages(panel).length, 2, 'dispose 后在途帧不得再投递');
  } finally {
    manager.dispose();
  }
});

test('FormPreviewManager 支持 VBE 前置/贴靠/代码窗口消息与暂停恢复轮询', async () => {
  const formPreview = loadFormPreview();
  const captureCalls: Array<{ target: string; project?: string; component?: string }> = [];
  const focusCalls: Array<{ target: string; project?: string; component?: string }> = [];
  const dockCalls: Array<{ target: string; x: number; y: number; width: number; height: number; project?: string; component?: string }> = [];
  const deps: FormVbeDeps = {
    pollIntervalMs: 20,
    isConnected: () => true,
    getFormDesigner: async () => ({
      project: 'Book1',
      component: 'UserForm1',
      caption: 'Demo',
      widthPt: 300,
      heightPt: 200,
      designerHash: 'hash-2',
      controls: [],
    }),
    captureVbeWindow: async (target, project, component) => {
      captureCalls.push({ target, project, component });
      return { target: 'designer', hwnd: 1, title: 'VBE', width: 100, height: 80, pngBase64: 'AAAA' };
    },
    focusVbeWindow: async (target, project, component) => { focusCalls.push({ target, project, component }); },
    dockVbeWindow: async (target, x, y, width, height, project, component) => {
      dockCalls.push({ target, x, y, width, height, project, component });
    },
  };
  const manager = new formPreview.FormPreviewManager(deps);
  try {
    await manager.show(fakeVbeUri('vbe:/Book1/UserForm1.frm'));
    const panel = fakeVscode.panels[fakeVscode.panels.length - 1]!;
    panel._dispatch({ type: 'setMode', mode: 'vbe' });
    await waitFor(() => captureCalls.length >= 1);

    panel._dispatch({ type: 'vbeFocus' });
    await waitFor(() => focusCalls.length === 1);
    assert.deepEqual(focusCalls[0], { target: 'designer', project: 'Book1', component: 'UserForm1' });
    assert.equal(dockCalls.length, 0, '仅前置不应调用 dockVbeWindow');

    panel._dispatch({ type: 'vbeFocus', action: 'dock', bounds: { x: 10.4, y: 20.6, width: 300, height: 400 } });
    await waitFor(() => dockCalls.length === 1);
    assert.deepEqual(dockCalls[0], {
      target: 'designer', x: 10, y: 21, width: 300, height: 400, project: 'Book1', component: 'UserForm1',
    });
    assert.equal(focusCalls.length, 2);

    panel._dispatch({ type: 'vbeShowCodeWindow' });
    await waitFor(() => focusCalls.length === 3);
    assert.equal(focusCalls[2]!.target, 'code');

    panel._dispatch({ type: 'setVbeLive', enabled: false });
    await sleep(30);
    const pausedCalls = captureCalls.length;
    await sleep(80);
    assert.equal(captureCalls.length, pausedCalls, '暂停实时刷新后停止轮询');

    panel._dispatch({ type: 'setVbeLive', enabled: true });
    await waitFor(() => captureCalls.length > pausedCalls);
  } finally {
    manager.dispose();
  }
});
