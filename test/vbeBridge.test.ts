import { test } from 'node:test';
import assert from 'node:assert/strict';
import { promises as fs } from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
import type * as vscode from 'vscode';
import {
  VbeFileSystemProvider,
  VbeManager,
} from '../src/vbe/bridge.js';
import { DefaultVbeSyncHost, VbeSyncManager, type VbeSyncHost } from '../src/vbe/syncManager.js';
import {
  buildVbeUri,
  computeVbeHash,
  kindToVbeType,
  stripVbeHeaders,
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
  type VbeProjectInfo,
} from '../src/vbe/types.js';

/* -------------------------------------------------------------------------- */
/* Test doubles                                                               */
/* -------------------------------------------------------------------------- */

function testKey(project: string, component: string): string {
  return `${project.toLowerCase()}\u0000${component.toLowerCase()}`;
}

function clone<T>(value: T): T {
  return JSON.parse(JSON.stringify(value)) as T;
}

function wait(ms: number): Promise<void> {
  return new Promise(resolve => setTimeout(resolve, ms));
}

function fakeUri(text: string): vscode.Uri {
  return {
    scheme: 'vbe',
    authority: '',
    path: text,
    query: '',
    fragment: '',
    fsPath: text,
    toString: () => text,
    with: () => fakeUri(text),
    toJSON: () => ({ scheme: 'vbe', path: text, external: text }),
  } as unknown as vscode.Uri;
}

class MockTransport implements VbeBridgeTransport {
  projects: VbeProjectInfo[] = [];
  codes = new Map<string, string>();
  designers = new Map<string, VbeFormDesignerSnapshot>();
  queuedChanges: VbePollChange[] = [];
  readonly listeners = new Set<(event: VbeBridgeEvent) => void>();

  connectCalls = 0;
  disconnectCalls = 0;
  listProjectsCalls = 0;
  pollCalls = 0;
  disposed = false;
  readonly setCodeCalls: Array<{ project: string; component: string; code: string }> = [];
  readonly setFormControlCalls: Array<{ project: string; component: string; controlName: string; properties: Record<string, unknown> }> = [];
  readonly addFormControlCalls: Array<{ project: string; component: string; controlType: string; name: string }> = [];
  readonly removeFormControlCalls: Array<{ project: string; component: string; controlName: string }> = [];
  failConnectError?: Error;

  seedProject(projectName: string, components: Array<{ name: string; kind: VbeComponentKind; code: string; designer?: VbeFormDesignerSnapshot }>): void {
    const project: VbeProjectInfo = {
      name: projectName,
      fileName: `${projectName}.xlsm`,
      protection: 0,
      components: [],
      references: [
        {
          name: 'VBA',
          description: 'Visual Basic For Applications',
          guid: '{000204EF-0000-0000-C000-000000000046}',
          major: 4,
          minor: 2,
          fullPath: 'C:\\Program Files\\Common Files\\Microsoft Shared\\VBA\\VBA7.1\\VBE7.DLL',
          isBroken: false,
          builtIn: true,
        },
      ],
    };
    for (const entry of components) {
      const info: VbeComponentInfo = {
        name: entry.name,
        kind: entry.kind,
        vbeType: kindToVbeType(entry.kind),
        lineCount: entry.code ? entry.code.split(/\r?\n/).length : 0,
        codeHash: computeVbeHash(entry.code),
      };
      if (entry.kind === 'document') {
        info.sheetName = entry.name;
        info.sheetVisible = -1;
      }
      project.components.push(info);
      this.codes.set(testKey(projectName, entry.name), entry.code);
      if (entry.designer) {
        const snapshot = clone(entry.designer);
        snapshot.designerHash = this.hashDesigner(snapshot);
        this.designers.set(testKey(projectName, entry.name), snapshot);
      }
    }
    this.projects.push(project);
  }

  getCode(project: string, component: string): string | undefined {
    return this.codes.get(testKey(project, component));
  }

  setRawCode(project: string, component: string, code: string): void {
    this.codes.set(testKey(project, component), code);
    for (const item of this.projects) {
      if (item.name.toLowerCase() !== project.toLowerCase()) {
        continue;
      }
      const comp = item.components.find(candidate => candidate.name.toLowerCase() === component.toLowerCase());
      if (comp) {
        comp.codeHash = computeVbeHash(code);
        comp.lineCount = code ? code.split(/\r?\n/).length : 0;
      }
    }
  }

  queueChange(change: VbePollChange): void {
    this.queuedChanges.push(change);
  }

  emit(event: VbeBridgeEvent): void {
    for (const listener of [...this.listeners]) {
      listener(event);
    }
  }

  hashDesigner(snapshot: VbeFormDesignerSnapshot): string {
    return computeVbeHash(JSON.stringify({
      caption: snapshot.caption,
      widthPt: snapshot.widthPt,
      heightPt: snapshot.heightPt,
      backColor: snapshot.backColor ?? null,
      foreColor: snapshot.foreColor ?? null,
      controls: snapshot.controls.map(control => ({
        name: control.name,
        type: control.type,
        progId: control.progId ?? '',
        leftPt: control.leftPt,
        topPt: control.topPt,
        widthPt: control.widthPt,
        heightPt: control.heightPt,
        caption: control.caption ?? null,
        text: control.text ?? null,
        value: control.value ?? null,
        visible: control.visible,
        enabled: control.enabled,
        tabIndex: control.tabIndex,
        backColor: control.backColor ?? null,
        foreColor: control.foreColor ?? null,
        fontName: control.fontName ?? null,
        fontSize: control.fontSize ?? null,
        fontBold: control.fontBold ?? null,
        fontItalic: control.fontItalic ?? null,
      })),
    }));
  }

  private findProject(project: string): VbeProjectInfo {
    const found = this.projects.find(item => item.name.toLowerCase() === project.toLowerCase());
    if (!found) {
      throw new Error(`mock project not found: ${project}`);
    }
    return found;
  }

  private findComponent(project: string, component: string): { projectInfo: VbeProjectInfo; componentInfo: VbeComponentInfo } {
    const projectInfo = this.findProject(project);
    const componentInfo = projectInfo.components.find(item => item.name.toLowerCase() === component.toLowerCase());
    if (!componentInfo) {
      throw new Error(`mock component not found: ${project}.${component}`);
    }
    return { projectInfo, componentInfo };
  }

  async connect(_options?: VbeConnectOptions): Promise<VbeConnectResult> {
    this.connectCalls++;
    if (this.failConnectError) {
      throw this.failConnectError;
    }
    return {
      connected: true,
      hostApp: 'Excel',
      hostVersion: '16.0',
      pid: 4242,
      projects: clone(this.projects),
      message: 'mock connected',
    };
  }

  async disconnect(): Promise<void> {
    this.disconnectCalls++;
    this.emit({ type: 'disconnected' });
  }

  async listProjects(): Promise<VbeProjectInfo[]> {
    this.listProjectsCalls++;
    return clone(this.projects);
  }

  async getComponentCode(project: string, component: string): Promise<VbeComponentCodeResult> {
    const { componentInfo } = this.findComponent(project, component);
    const code = this.codes.get(testKey(project, component)) ?? '';
    const codeHash = computeVbeHash(code);
    componentInfo.codeHash = codeHash;
    return {
      project: this.findProject(project).name,
      component: componentInfo.name,
      kind: componentInfo.kind,
      vbeType: componentInfo.vbeType,
      code,
      codeHash,
    };
  }

  async setComponentCode(project: string, component: string, bodyCode: string): Promise<{ codeHash: string }> {
    const { projectInfo, componentInfo } = this.findComponent(project, component);
    const stored = stripVbeHeaders(bodyCode);
    this.codes.set(testKey(project, component), stored);
    const codeHash = computeVbeHash(stored);
    componentInfo.codeHash = codeHash;
    componentInfo.lineCount = stored ? stored.split(/\r?\n/).length : 0;
    this.setCodeCalls.push({ project: projectInfo.name, component: componentInfo.name, code: stored });
    return { codeHash };
  }

  async addComponent(project: string, kind: VbeComponentKind, name?: string): Promise<VbeComponentInfo> {
    const projectInfo = this.findProject(project);
    const actualName = name ?? `Module${projectInfo.components.length + 1}`;
    if (projectInfo.components.some(item => item.name.toLowerCase() === actualName.toLowerCase())) {
      throw new Error(`mock component already exists: ${actualName}`);
    }
    const info: VbeComponentInfo = {
      name: actualName,
      kind,
      vbeType: kindToVbeType(kind),
      lineCount: 0,
      codeHash: computeVbeHash(''),
    };
    projectInfo.components.push(info);
    this.codes.set(testKey(project, actualName), '');
    return clone(info);
  }

  async removeComponent(project: string, component: string): Promise<void> {
    const projectInfo = this.findProject(project);
    projectInfo.components = projectInfo.components.filter(item => item.name.toLowerCase() !== component.toLowerCase());
    this.codes.delete(testKey(project, component));
    this.designers.delete(testKey(project, component));
  }

  async renameComponent(project: string, oldName: string, newName: string): Promise<void> {
    const { componentInfo } = this.findComponent(project, oldName);
    const oldKey = testKey(project, oldName);
    const newKey = testKey(project, newName);
    const code = this.codes.get(oldKey);
    this.codes.delete(oldKey);
    if (code !== undefined) {
      this.codes.set(newKey, code);
    }
    const designer = this.designers.get(oldKey);
    this.designers.delete(oldKey);
    if (designer) {
      designer.component = newName;
      this.designers.set(newKey, designer);
    }
    componentInfo.name = newName;
  }

  async runMacro(_project: string, _component: string, _procedure: string, _args?: unknown[]): Promise<VbeMacroResult> {
    return { ok: true, value: '', valueType: 'Empty' };
  }

  async evalImmediate(_project: string, expression: string): Promise<VbeImmediateResult> {
    return { ok: true, output: expression };
  }

  async getFormDesigner(project: string, component: string): Promise<VbeFormDesignerSnapshot> {
    const { componentInfo } = this.findComponent(project, component);
    const key = testKey(project, component);
    let snapshot = this.designers.get(key);
    if (!snapshot) {
      snapshot = {
        project: this.findProject(project).name,
        component: componentInfo.name,
        caption: componentInfo.name,
        widthPt: 300,
        heightPt: 200,
        designerHash: '',
        controls: [],
      };
      snapshot.designerHash = this.hashDesigner(snapshot);
      this.designers.set(key, snapshot);
    }
    return clone(snapshot);
  }

  async setFormControl(
    project: string,
    component: string,
    controlName: string,
    properties: Record<string, unknown>,
  ): Promise<VbeFormDesignerSnapshot> {
    this.setFormControlCalls.push({ project, component, controlName, properties: clone(properties) });
    const key = testKey(project, component);
    const snapshot = await this.getFormDesigner(project, component);
    if (controlName === '__FORM__') {
      this.applyControlProps(snapshot, properties);
    } else {
      const control = snapshot.controls.find(item => item.name.toLowerCase() === controlName.toLowerCase());
      if (!control) {
        throw new Error(`mock form control not found: ${controlName}`);
      }
      this.applyControlProps(control, properties);
    }
    snapshot.designerHash = this.hashDesigner(snapshot);
    this.designers.set(key, snapshot);
    return clone(snapshot);
  }

  async addFormControl(
    project: string,
    component: string,
    controlType: string,
    name: string,
    boundsPt: { left: number; top: number; width: number; height: number },
  ): Promise<VbeFormDesignerSnapshot> {
    this.addFormControlCalls.push({ project, component, controlType, name });
    const key = testKey(project, component);
    const snapshot = await this.getFormDesigner(project, component);
    if (snapshot.controls.some(item => item.name.toLowerCase() === name.toLowerCase())) {
      throw new Error(`mock form control already exists: ${name}`);
    }
    const control: VbeFormControlInfo = {
      name,
      type: controlType.includes('.') ? controlType.split('.').pop()! : controlType,
      leftPt: boundsPt.left,
      topPt: boundsPt.top,
      widthPt: boundsPt.width,
      heightPt: boundsPt.height,
      visible: true,
      enabled: true,
      tabIndex: snapshot.controls.length,
    };
    snapshot.controls.push(control);
    snapshot.designerHash = this.hashDesigner(snapshot);
    this.designers.set(key, snapshot);
    return clone(snapshot);
  }

  async removeFormControl(project: string, component: string, controlName: string): Promise<VbeFormDesignerSnapshot> {
    this.removeFormControlCalls.push({ project, component, controlName });
    const key = testKey(project, component);
    const snapshot = await this.getFormDesigner(project, component);
    snapshot.controls = snapshot.controls.filter(item => item.name.toLowerCase() !== controlName.toLowerCase());
    snapshot.designerHash = this.hashDesigner(snapshot);
    this.designers.set(key, snapshot);
    return clone(snapshot);
  }

  async captureVbeWindow(target: 'designer' | 'main'): Promise<{ target: 'designer' | 'main'; hwnd: number; title: string; width: number; height: number; pngBase64: string }> {
    return { target, hwnd: 101, title: 'Mock VBE', width: 640, height: 480, pngBase64: 'iVBORw0KGgo=' };
  }

  async focusVbeWindow(_target: 'designer' | 'main' | 'code'): Promise<void> {
    // no-op
  }

  async dockVbeWindow(): Promise<void> {
    // no-op
  }

  async pollChanges(): Promise<{ changes: VbePollChange[]; projects: VbeProjectInfo[] }> {
    this.pollCalls++;
    const changes = this.queuedChanges.splice(0);
    return { changes, projects: clone(this.projects) };
  }

  onEvent(listener: (event: VbeBridgeEvent) => void): { dispose(): void } {
    this.listeners.add(listener);
    return { dispose: () => { this.listeners.delete(listener); } };
  }

  dispose(): void {
    this.disposed = true;
    this.listeners.clear();
  }

  private applyControlProps(target: object, properties: Record<string, unknown>): void {
    const record = target as Record<string, unknown>;
    for (const [key, value] of Object.entries(properties)) {
      switch (key) {
        case 'leftPt':
        case 'topPt':
        case 'widthPt':
        case 'heightPt':
        case 'tabIndex':
          record[key] = Number(value);
          break;
        case 'visible':
        case 'enabled':
        case 'fontBold':
        case 'fontItalic':
          record[key] = Boolean(value);
          break;
        case 'backColor':
        case 'foreColor':
        case 'fontSize':
          record[key] = Number(value);
          break;
        default:
          record[key] = value === null || value === undefined ? value : String(value);
          break;
      }
    }
  }
}

async function connectMock(projectName: string, components: Parameters<MockTransport['seedProject']>[1]): Promise<{ mock: MockTransport; manager: VbeManager }> {
  const mock = new MockTransport();
  mock.seedProject(projectName, components);
  const manager = new VbeManager(mock, { autoPoll: false });
  const result = await manager.connect();
  assert.equal(result.connected, true);
  return { mock, manager };
}

async function makeTempDir(): Promise<string> {
  return fs.mkdtemp(path.join(os.tmpdir(), 'vbadminx-vbe-test-'));
}

async function removeTempDir(dir: string): Promise<void> {
  await fs.rm(dir, { recursive: true, force: true });
}

/* -------------------------------------------------------------------------- */
/* VbeManager                                                                 */
/* -------------------------------------------------------------------------- */

test('VbeManager transitions status, caches projects and emits polled changes', async () => {
  const { mock, manager } = await connectMock('Book1', [
    { name: 'Module1', kind: 'standard', code: 'Sub Main()\r\nEnd Sub' },
  ]);
  const statuses: VbeConnectionStatus[] = [];
  const projectEvents: VbeProjectInfo[][] = [];
  const changeEvents: VbePollChange[][] = [];
  const subscriptions = [
    manager.onDidChangeState(status => statuses.push(status)),
    manager.onDidChangeProjects(projects => projectEvents.push(projects)),
    manager.onDidReceiveChanges(payload => changeEvents.push(payload.changes)),
  ];

  assert.equal(manager.status, 'connected');
  assert.equal(manager.connected, true);
  assert.equal(manager.hostApp, 'Excel');
  assert.equal(manager.hostVersion, '16.0');
  assert.equal(manager.pid, 4242);
  assert.equal(manager.getConnectionInfo().connected, true);

  const code = await manager.getComponentCode('Book1', 'Module1');
  assert.equal(code.code, 'Sub Main()\r\nEnd Sub');
  assert.equal(code.codeHash, computeVbeHash(code.code));
  assert.equal(code.kind, 'standard');

  const setResult = await manager.setComponentCode('Book1', 'Module1', 'Attribute VB_Name = "Module1"\r\nSub Main()\r\n    Beep\r\nEnd Sub');
  const stored = 'Sub Main()\r\n    Beep\r\nEnd Sub';
  assert.equal(setResult.codeHash, computeVbeHash(stored));
  assert.equal(mock.getCode('Book1', 'Module1'), stored);
  assert.equal(manager.projects[0]!.components[0]!.codeHash, setResult.codeHash);

  const newCode = 'Sub Main()\r\n    MsgBox "changed"\r\nEnd Sub';
  mock.setRawCode('Book1', 'Module1', newCode);
  mock.queueChange({
    kind: 'codeChanged',
    project: 'Book1',
    component: 'Module1',
    componentKind: 'standard',
    code: newCode,
    codeHash: computeVbeHash(newCode),
  });
  const polled = await manager.pollOnce();
  assert.equal(mock.pollCalls, 1);
  assert.equal(polled.changes.length, 1);
  assert.equal(polled.changes[0]!.kind, 'codeChanged');
  assert.equal(changeEvents.length, 1);
  assert.equal(manager.projects[0]!.components[0]!.codeHash, computeVbeHash(newCode));
  assert.ok(projectEvents.length >= 2, 'projects event fires after mutation and poll');

  mock.emit({ type: 'error', message: 'worker crashed' });
  assert.equal(manager.status, 'error');
  assert.equal(manager.lastError, 'worker crashed');
  assert.equal(manager.connected, false);

  await assert.rejects(manager.getComponentCode('Book1', 'Module1'), /尚未连接/);

  await manager.disconnect();
  assert.equal(manager.status, 'disconnected');
  assert.equal(manager.connected, false);
  assert.equal(manager.projects.length, 0);
  assert.equal(mock.disconnectCalls, 1);
  assert.deepEqual(statuses, ['error', 'disconnected']);
  for (const subscription of subscriptions) {
    subscription.dispose();
  }
  manager.dispose();
  assert.equal(mock.disposed, true);
});

test('VbeManager connect failure enters error state and connect transitions are emitted', async () => {
  const mock = new MockTransport();
  mock.failConnectError = new Error('AccessVBOM=0');
  const manager = new VbeManager(mock, { autoPoll: false });
  const statuses: VbeConnectionStatus[] = [];
  manager.onDidChangeState(status => statuses.push(status));
  await assert.rejects(manager.connect(), /AccessVBOM=0/);
  assert.equal(manager.status, 'error');
  assert.equal(manager.lastError, 'AccessVBOM=0');
  assert.deepEqual(statuses, ['connecting', 'error']);

  mock.failConnectError = undefined;
  mock.seedProject('Book1', [{ name: 'Module1', kind: 'standard', code: '' }]);
  const result = await manager.connect();
  assert.equal(result.connected, true);
  assert.equal(manager.status, 'connected');
  assert.deepEqual(statuses, ['connecting', 'error', 'connecting', 'connected']);
  manager.dispose();
});

test('VbeManager polling timer polls while connected and stops on dispose', async () => {
  const mock = new MockTransport();
  mock.seedProject('Book1', [{ name: 'Module1', kind: 'standard', code: 'Sub A()\r\nEnd Sub' }]);
  const manager = new VbeManager(mock, { autoPoll: true, pollIntervalMs: 15 });
  await manager.connect();
  await wait(70);
  const callsAfterPolling = mock.pollCalls;
  assert.ok(callsAfterPolling >= 1, `expected polling calls, got ${callsAfterPolling}`);
  manager.dispose();
  await wait(50);
  assert.equal(mock.pollCalls, callsAfterPolling);
});

/* -------------------------------------------------------------------------- */
/* VbeFileSystemProvider                                                      */
/* -------------------------------------------------------------------------- */

test('VbeFileSystemProvider reads, writes, creates, renames and deletes VBE components', async () => {
  const { mock, manager } = await connectMock('Book1', [
    { name: 'Module1', kind: 'standard', code: 'Sub Old()\r\nEnd Sub' },
    { name: 'Class1', kind: 'class', code: 'Public Value As Long' },
  ]);
  const provider = new VbeFileSystemProvider(manager);
  const events: Array<{ type: number; uri: string }> = [];
  const subscription = provider.onDidChangeFile(changes => {
    for (const change of changes) {
      events.push({ type: change.type, uri: change.uri.toString() });
    }
  });

  assert.deepEqual(await provider.readDirectory(fakeUri('vbe:/')), [['Book1', 2]]);
  assert.deepEqual(await provider.readDirectory(fakeUri('vbe:/Book1')), [
    ['Module1.bas', 1],
    ['Class1.cls', 1],
  ]);
  assert.equal((await provider.stat(fakeUri('vbe:/'))).type, 2);
  assert.equal((await provider.stat(fakeUri('vbe:/Book1'))).type, 2);
  await assert.rejects(provider.readDirectory(fakeUri('vbe:/Book1/Module1.bas')), /不是目录/);
  await assert.rejects(provider.stat(fakeUri('vbe:/Missing/Module1.bas')), /找不到 VBE 工程/);
  await assert.rejects(provider.readFile(fakeUri('vbe:/Book1/Missing.bas')), /找不到 VBE 组件/);
  await assert.rejects(provider.readFile(fakeUri('vbe:/Book1/Module1.cls')), /扩展名/);

  const stat = await provider.stat(fakeUri('vbe:/Book1/Module1.bas'));
  assert.equal(stat.type, 1);
  assert.equal(stat.size, Buffer.byteLength('Sub Old()\r\nEnd Sub', 'utf8'));
  const bytes = await provider.readFile(fakeUri('vbe:/Book1/Module1.bas'));
  assert.equal(new TextDecoder().decode(bytes), 'Sub Old()\r\nEnd Sub');

  const updated = 'Attribute VB_Name = "Module1"\r\nSub NewCode()\r\nEnd Sub';
  await provider.writeFile(fakeUri('vbe:/Book1/Module1.bas'), new TextEncoder().encode(updated), { create: false, overwrite: true });
  assert.equal(mock.getCode('Book1', 'Module1'), 'Sub NewCode()\r\nEnd Sub');
  assert.equal(mock.setCodeCalls.length, 1);
  assert.equal(mock.setCodeCalls[0]!.code, 'Sub NewCode()\r\nEnd Sub');
  assert.equal(new TextDecoder().decode(await provider.readFile(fakeUri('vbe:/Book1/Module1.bas'))), 'Sub NewCode()\r\nEnd Sub');
  assert.deepEqual(events.map(event => event.type), [2]);

  // Creating a non-existent component through writeFile({create:true}).
  await provider.writeFile(
    fakeUri('vbe:/Book1/Created.bas'),
    new TextEncoder().encode('Sub Created()\r\nEnd Sub'),
    { create: true, overwrite: false },
  );
  assert.equal(mock.getCode('Book1', 'Created'), 'Sub Created()\r\nEnd Sub');
  assert.ok(manager.projects[0]!.components.some(component => component.name === 'Created'));
  assert.equal(new TextDecoder().decode(await provider.readFile(fakeUri('vbe:/Book1/Created.bas'))), 'Sub Created()\r\nEnd Sub');

  // Rename keeps the component kind extension invariant.
  await assert.rejects(
    provider.rename(fakeUri('vbe:/Book1/Module1.bas'), fakeUri('vbe:/Book1/Module1.cls'), { overwrite: false }),
    /不能改变 VBE 组件类型/,
  );
  await provider.rename(fakeUri('vbe:/Book1/Module1.bas'), fakeUri('vbe:/Book1/Renamed.bas'), { overwrite: false });
  assert.equal(mock.getCode('Book1', 'Renamed'), 'Sub NewCode()\r\nEnd Sub');
  assert.equal(mock.getCode('Book1', 'Module1'), undefined);
  await assert.rejects(provider.stat(fakeUri('vbe:/Book1/Module1.bas')), /找不到 VBE 组件/);
  assert.equal((await provider.stat(fakeUri('vbe:/Book1/Renamed.bas'))).type, 1);

  // Delete removes the component.
  await provider.delete(fakeUri('vbe:/Book1/Renamed.bas'), { recursive: false });
  assert.equal(mock.getCode('Book1', 'Renamed'), undefined);
  assert.ok(!manager.projects[0]!.components.some(component => component.name === 'Renamed'));
  await assert.rejects(provider.readFile(fakeUri('vbe:/Book1/Renamed.bas')), /找不到 VBE 组件/);
  await assert.rejects(provider.delete(fakeUri('vbe:/Book1'), { recursive: true }), /不能删除 VBE 工程目录/);

  // Directory creation is an implicit no-op.
  await provider.createDirectory(fakeUri('vbe:/Book1/Nested'));
  const watch = provider.watch(fakeUri('vbe:/Book1'), { recursive: true, excludes: [] });
  watch.dispose();

  // Manager poll changes are translated into provider file events.
  const before = events.length;
  mock.queueChange({
    kind: 'codeChanged',
    project: 'Book1',
    component: 'Class1',
    componentKind: 'class',
    code: 'Public Value As Long\r\nPublic Other As Long',
    codeHash: computeVbeHash('Public Value As Long\r\nPublic Other As Long'),
  });
  await manager.pollOnce();
  const newEvents = events.slice(before);
  assert.deepEqual(newEvents, [{
    type: 2,
    uri: buildVbeUri('Book1', 'Class1', 'class'),
  }]);
  assert.ok(newEvents.some(event => event.uri.endsWith('/Class1.cls')));

  subscription.dispose();
  provider.dispose();
  manager.dispose();
});

test('VbeFileSystemProvider rejects filesystem access while disconnected', async () => {
  const mock = new MockTransport();
  mock.seedProject('Book1', [{ name: 'Module1', kind: 'standard', code: 'Sub A()\r\nEnd Sub' }]);
  const manager = new VbeManager(mock, { autoPoll: false });
  const provider = new VbeFileSystemProvider(manager);
  await assert.rejects(provider.readFile(fakeUri('vbe:/Book1/Module1.bas')), /尚未连接/);
  await assert.rejects(provider.readDirectory(fakeUri('vbe:/')), /尚未连接/);
  provider.dispose();
  manager.dispose();
});

/* -------------------------------------------------------------------------- */
/* VbeSyncManager                                                             */
/* -------------------------------------------------------------------------- */

test('VbeSyncManager syncs headers bidirectionally with echo suppression', async () => {
  const dir = await makeTempDir();
  try {
    const codeV1 = 'Sub Hello()\r\n    MsgBox "Hi"\r\nEnd Sub\r\n';
    const { mock, manager } = await connectMock('Book1', [
      { name: 'Module1', kind: 'standard', code: codeV1 },
      { name: 'Class1', kind: 'class', code: 'Public Value As Long\r\n' },
    ]);
    const file = path.join(dir, 'Module1.bas');
    const uri = pathToFileURL(file).href;
    const header = 'Attribute VB_Name = "Module1"';
    await fs.writeFile(file, `${header}\r\n${codeV1}`, 'utf8');

    const classFile = path.join(dir, 'Class1.cls');
    const classUri = pathToFileURL(classFile).href;
    const classHeader = [
      'VERSION 1.0 CLASS',
      'BEGIN',
      '  MultiUse = -1  \'True',
      'END',
      'Attribute VB_Name = "Class1"',
      'Attribute VB_GlobalNameSpace = False',
      'Attribute VB_Creatable = False',
      'Attribute VB_PredeclaredId = False',
      'Attribute VB_Exposed = False',
    ].join('\r\n');
    await fs.writeFile(classFile, `${classHeader}\r\nPublic Value As Long\r\n`, 'utf8');

    const sync = new VbeSyncManager(manager, { projectRoot: dir, mode: 'manual', syncDesigner: false });

    // Initial equal content establishes a mapping without writing.
    const first = await sync.syncFile(uri);
    assert.equal(first.action, 'inSync');
    assert.equal(mock.setCodeCalls.length, 0);
    const mapping1 = sync.getMapping('Book1', 'Module1');
    assert.ok(mapping1);
    assert.equal(mapping1.lastDirection, 'initial');
    assert.equal(mapping1.lastSyncedHash, computeVbeHash(codeV1));

    // Local body change with header intact -> push strips headers and writes only body to VBE.
    const codeLocal = 'Sub Hello()\r\n    MsgBox "Local"\r\nEnd Sub';
    await fs.writeFile(file, `${header}\r\n${codeLocal}`, 'utf8');
    const pushed = await sync.syncFile(uri);
    assert.equal(pushed.action, 'pushed');
    assert.equal(mock.getCode('Book1', 'Module1'), codeLocal);
    assert.equal(mock.setCodeCalls.length, 1);
    assert.ok(!mock.getCode('Book1', 'Module1')!.includes('Attribute VB_Name'));
    assert.ok((await fs.readFile(file, 'utf8')).startsWith(`${header}\r\n`));
    const mapping2 = sync.getMapping('Book1', 'Module1');
    assert.equal(mapping2!.lastDirection, 'localToVbe');
    assert.equal(mapping2!.lastSyncedHash, computeVbeHash(codeLocal));

    // Echo suppression: syncing again right after push does nothing.
    assert.equal((await sync.syncFile(uri)).action, 'inSync');
    assert.equal(mock.setCodeCalls.length, 1);

    // VBE change -> pull preserves the local export header.
    const codeVbe = 'Sub Hello()\r\n    MsgBox "FromVBE"\r\nEnd Sub\r\n';
    mock.setRawCode('Book1', 'Module1', codeVbe);
    const pulled = await sync.syncFile(uri);
    assert.equal(pulled.action, 'pulled');
    assert.equal(mock.setCodeCalls.length, 1);
    const localAfterPull = await fs.readFile(file, 'utf8');
    assert.ok(localAfterPull.startsWith(`${header}\r\n`), 'header is preserved on pull');
    assert.ok(localAfterPull.includes('MsgBox "FromVBE"'));
    assert.ok(!localAfterPull.includes('MsgBox "Local"'));
    assert.equal(sync.getMapping('Book1', 'Module1')!.lastDirection, 'vbeToLocal');
    assert.equal((await sync.syncFile(uri)).action, 'inSync');

    // Class module header preservation & stripping across push.
    await fs.writeFile(classFile, `${classHeader}\r\nPublic Value As Long\r\n`, 'utf8');
    assert.equal((await sync.syncFile(classUri)).action, 'inSync');
    await fs.writeFile(classFile, `${classHeader}\r\nPublic Value As Long\r\nPublic Extra As String\r\n`, 'utf8');
    const classResult = await sync.syncFile(classUri);
    assert.equal(classResult.action, 'pushed');
    assert.equal(mock.getCode('Book1', 'Class1'), 'Public Value As Long\r\nPublic Extra As String\r\n');
    const classBack = await sync.syncFile(classUri);
    assert.equal(classBack.action, 'inSync');

    // Echo suppression on VBE poll: codeChanged equal to lastSyncedHash is ignored.
    mock.queueChange({
      kind: 'codeChanged',
      project: 'Book1',
      component: 'Module1',
      componentKind: 'standard',
      code: codeVbe,
      codeHash: computeVbeHash(codeVbe),
    });
    const setCallsBeforeEcho = mock.setCodeCalls.length;
    await manager.pollOnce();
    await sync.whenIdle();
    assert.equal(mock.setCodeCalls.length, setCallsBeforeEcho);
    assert.ok((await fs.readFile(file, 'utf8')).includes('MsgBox "FromVBE"'));

    sync.dispose();
    manager.dispose();
  } finally {
    await removeTempDir(dir);
  }
});

test('VbeSyncManager auto-pulls VBE changes, debounces local edits and respects modes', async () => {
  const dir = await makeTempDir();
  try {
    const codeV1 = 'Sub Run()\r\n    Debug.Print "v1"\r\nEnd Sub\r\n';
    const { mock, manager } = await connectMock('Book1', [
      { name: 'Module1', kind: 'standard', code: codeV1 },
    ]);
    const file = path.join(dir, 'Module1.bas');
    const uri = pathToFileURL(file).href;
    const header = 'Attribute VB_Name = "Module1"';
    await fs.writeFile(file, `${header}\r\n${codeV1}`, 'utf8');

    const sync = new VbeSyncManager(manager, { projectRoot: dir, mode: 'realtime', debounceMs: 25, syncDesigner: false });
    assert.equal((await sync.syncFile(uri)).action, 'inSync');

    // Simulated VBE edit arrives through manager polling -> local file is pulled.
    const codeV2 = 'Sub Run()\r\n    Debug.Print "v2"\r\nEnd Sub\r\n';
    mock.setRawCode('Book1', 'Module1', codeV2);
    mock.queueChange({
      kind: 'codeChanged',
      project: 'Book1',
      component: 'Module1',
      componentKind: 'standard',
      code: codeV2,
      codeHash: computeVbeHash(codeV2),
    });
    await manager.pollOnce();
    await sync.whenIdle();
    const pulledText = await fs.readFile(file, 'utf8');
    assert.ok(pulledText.startsWith(`${header}\r\n`));
    assert.ok(pulledText.includes('"v2"'));
    assert.equal(sync.getMapping('Book1', 'Module1')!.lastDirection, 'vbeToLocal');

    // Pulling an echo of our own write must not push anything back.
    assert.equal(mock.setCodeCalls.length, 0);

    // Realtime debounce: rapid local edits coalesce into one push after the debounce window.
    const codeLocal = 'Sub Run()\r\n    Debug.Print "local"\r\nEnd Sub';
    await fs.writeFile(file, `${header}\r\n${codeLocal}`, 'utf8');
    sync.notifyLocalChange(uri, 'change');
    sync.notifyLocalChange(uri, 'change');
    assert.equal(mock.setCodeCalls.length, 0, 'debounced push must wait for the timer');
    await wait(70);
    assert.equal(mock.setCodeCalls.length, 1, 'two rapid edits coalesce into one push');
    assert.equal(mock.getCode('Book1', 'Module1'), codeLocal);

    // Echo suppression: the local write triggered by VBE pull does not loop.
    const codeV3 = 'Sub Run()\r\n    Debug.Print "v3"\r\nEnd Sub\r\n';
    mock.setRawCode('Book1', 'Module1', codeV3);
    mock.queueChange({
      kind: 'codeChanged',
      project: 'Book1',
      component: 'Module1',
      componentKind: 'standard',
      code: codeV3,
      codeHash: computeVbeHash(codeV3),
    });
    await manager.pollOnce();
    await sync.whenIdle();
    assert.ok((await fs.readFile(file, 'utf8')).includes('"v3"'));
    sync.notifyLocalChange(uri, 'change');
    await wait(60);
    assert.equal(mock.setCodeCalls.length, 1, 'pulled content must not be pushed back');

    // onSave mode: document change events are ignored, save events push.
    sync.setMode('onSave');
    const codeSave = 'Sub Run()\r\n    Debug.Print "saved"\r\nEnd Sub';
    await fs.writeFile(file, `${header}\r\n${codeSave}`, 'utf8');
    sync.notifyLocalChange(uri, 'change');
    await wait(50);
    assert.equal(mock.setCodeCalls.length, 1);
    sync.notifyLocalChange(uri, 'save');
    await wait(30);
    assert.equal(mock.setCodeCalls.length, 2);
    assert.equal(mock.getCode('Book1', 'Module1'), codeSave);

    // manual mode: notifications are ignored, explicit syncFile still works.
    sync.setMode('manual');
    const codeManual = 'Sub Run()\r\n    Debug.Print "manual"\r\nEnd Sub';
    await fs.writeFile(file, `${header}\r\n${codeManual}`, 'utf8');
    sync.notifyLocalChange(uri, 'change');
    sync.notifyLocalChange(uri, 'save');
    await wait(40);
    assert.equal(mock.setCodeCalls.length, 2);
    assert.equal((await sync.syncFile(uri)).action, 'pushed');
    assert.equal(mock.setCodeCalls.length, 3);
    assert.equal(mock.getCode('Book1', 'Module1'), codeManual);

    sync.dispose();
    manager.dispose();
  } finally {
    await removeTempDir(dir);
  }
});

test('VbeSyncManager detects conflicts and resolves them by local or VBE choice', async () => {
  const dir = await makeTempDir();
  try {
    const codeV1 = 'Sub Work()\r\n    MsgBox "same"\r\nEnd Sub\r\n';
    const { mock, manager } = await connectMock('Book1', [
      { name: 'Module1', kind: 'standard', code: codeV1 },
    ]);
    const file = path.join(dir, 'Module1.bas');
    const uri = pathToFileURL(file).href;
    const header = 'Attribute VB_Name = "Module1"';
    await fs.writeFile(file, `${header}\r\n${codeV1}`, 'utf8');

    const sync = new VbeSyncManager(manager, { projectRoot: dir, mode: 'manual', syncDesigner: false });
    assert.equal((await sync.syncFile(uri)).action, 'inSync');

    // Both sides change to different bodies -> conflict, neither side overwritten.
    const localV2 = 'Sub Work()\r\n    MsgBox "local v2"\r\nEnd Sub';
    const vbeV2 = 'Sub Work()\r\n    MsgBox "vbe v2"\r\nEnd Sub\r\n';
    await fs.writeFile(file, `${header}\r\n${localV2}`, 'utf8');
    mock.setRawCode('Book1', 'Module1', vbeV2);
    const conflictResult = await sync.syncFile(uri);
    assert.equal(conflictResult.action, 'conflict');
    assert.ok(conflictResult.conflict);
    assert.equal(sync.getConflicts().length, 1);
    assert.equal(sync.getConflicts()[0]!.vbeCode, vbeV2);
    assert.ok(sync.getConflicts()[0]!.localCode.includes('local v2'));
    assert.equal(mock.getCode('Book1', 'Module1'), vbeV2);
    assert.ok((await fs.readFile(file, 'utf8')).includes('local v2'));

    // Resolve in favor of local -> VBE receives local body without export headers.
    await sync.resolveConflict('Book1', 'Module1', 'local');
    assert.equal(sync.getConflicts().length, 0);
    assert.equal(mock.getCode('Book1', 'Module1'), localV2);
    assert.ok(sync.getMapping('Book1', 'Module1')!.lastSyncedHash === computeVbeHash(localV2));
    assert.equal((await sync.syncFile(uri)).action, 'inSync');

    // Create another conflict and resolve in favor of VBE -> local file rewritten with header preserved.
    const localV3 = 'Sub Work()\r\n    MsgBox "local v3"\r\nEnd Sub';
    const vbeV3 = 'Sub Work()\r\n    MsgBox "vbe v3"\r\nEnd Sub\r\n';
    await fs.writeFile(file, `${header}\r\n${localV3}`, 'utf8');
    mock.setRawCode('Book1', 'Module1', vbeV3);
    assert.equal((await sync.syncFile(uri)).action, 'conflict');
    await sync.resolveConflict('Book1', 'Module1', 'vbe');
    assert.equal(sync.getConflicts().length, 0);
    const resolvedLocal = await fs.readFile(file, 'utf8');
    assert.ok(resolvedLocal.startsWith(`${header}\r\n`));
    assert.ok(resolvedLocal.includes('vbe v3'));
    assert.equal(sync.getMapping('Book1', 'Module1')!.lastDirection, 'vbeToLocal');
    assert.equal((await sync.syncFile(uri)).action, 'inSync');

    // VBE poll change while local has unsynced edits -> conflict recorded, local not overwritten.
    const localV4 = 'Sub Work()\r\n    MsgBox "local v4"\r\nEnd Sub';
    const vbeV4 = 'Sub Work()\r\n    MsgBox "vbe v4"\r\nEnd Sub\r\n';
    await fs.writeFile(file, `${header}\r\n${localV4}`, 'utf8');
    mock.setRawCode('Book1', 'Module1', vbeV4);
    mock.queueChange({
      kind: 'codeChanged',
      project: 'Book1',
      component: 'Module1',
      componentKind: 'standard',
      code: vbeV4,
      codeHash: computeVbeHash(vbeV4),
    });
    const realtimeSync = sync;
    realtimeSync.setMode('realtime');
    await manager.pollOnce();
    await sync.whenIdle();
    assert.equal(sync.getConflicts().length, 1);
    assert.ok((await fs.readFile(file, 'utf8')).includes('local v4'));
    await assert.rejects(sync.resolveConflict('Book1', 'Missing', 'local'), /没有找到冲突/);

    sync.dispose();
    manager.dispose();
  } finally {
    await removeTempDir(dir);
  }
});

test('VbeSyncManager pullAll and pushAll scan workspace files and preserve headers', async () => {
  const dir = await makeTempDir();
  try {
    const module1Code = 'Sub A()\r\n    MsgBox "v1"\r\nEnd Sub\r\n';
    const module2Code = 'Sub B()\r\n    MsgBox "b"\r\nEnd Sub\r\n';
    const { mock, manager } = await connectMock('Book1', [
      { name: 'Module1', kind: 'standard', code: module1Code },
      { name: 'Module2', kind: 'standard', code: module2Code },
    ]);
    const header = 'Attribute VB_Name = "Module1"';
    const module1File = path.join(dir, 'Module1.bas');
    await fs.writeFile(module1File, `${header}\r\n${module1Code}`, 'utf8');

    // pushAll creates NewModule in VBE from an untracked local file, keeps Module1 in sync.
    await fs.writeFile(path.join(dir, 'NewModule.bas'), 'Sub NewOne()\r\n    Beep\r\nEnd Sub\r\n', 'utf8');
    const sync = new VbeSyncManager(manager, { projectRoot: dir, mode: 'manual', syncDesigner: false });
    const pushSummary = await sync.pushAll();
    assert.equal(pushSummary.conflicts, 0);
    assert.equal(pushSummary.pushed, 1);
    assert.equal(mock.getCode('Book1', 'NewModule'), 'Sub NewOne()\r\n    Beep\r\nEnd Sub\r\n');
    assert.ok(manager.projects[0]!.components.some(component => component.name === 'NewModule'));
    assert.ok(sync.getMapping('Book1', 'NewModule'));
    assert.ok(sync.getMapping('Book1', 'Module1'));

    // VBE side changes -> pullAll updates existing file (header kept) and creates missing file.
    mock.setRawCode('Book1', 'Module1', 'Sub A()\r\n    MsgBox "v2"\r\nEnd Sub\r\n');
    mock.setRawCode('Book1', 'Module2', 'Sub B()\r\n    MsgBox "b2"\r\nEnd Sub\r\n');
    mock.setRawCode('Book1', 'NewModule', 'Sub NewOne()\r\n    Beep\r\nEnd Sub\r\n');
    const pullSummary = await sync.pullAll();
    assert.equal(pullSummary.conflicts, 0);
    assert.equal(pullSummary.pulled, 3);
    const module1Text = await fs.readFile(module1File, 'utf8');
    assert.ok(module1Text.startsWith(`${header}\r\n`));
    assert.ok(module1Text.includes('"v2"'));
    const module2Text = await fs.readFile(path.join(dir, 'Module2.bas'), 'utf8');
    assert.ok(module2Text.includes('Attribute VB_Name = "Module2"'));
    assert.ok(module2Text.includes('"b2"'));
    assert.equal(sync.getMappings().length, 3);

    // Local edit after mapping -> pushAll pushes only Module1 and keeps headers out of VBE.
    const localEdit = 'Sub A()\r\n    MsgBox "pushed from local"\r\nEnd Sub';
    await fs.writeFile(module1File, `${header}\r\n${localEdit}`, 'utf8');
    const secondPush = await sync.pushAll();
    assert.equal(secondPush.conflicts, 0);
    assert.equal(secondPush.pushed, 1);
    assert.equal(mock.getCode('Book1', 'Module1'), localEdit);
    assert.ok(!mock.getCode('Book1', 'Module1')!.includes('Attribute'));

    // Both sides changed -> pullAll records a conflict instead of overwriting local.
    const localConflict = 'Sub A()\r\n    MsgBox "local conflict"\r\nEnd Sub';
    await fs.writeFile(module1File, `${header}\r\n${localConflict}`, 'utf8');
    mock.setRawCode('Book1', 'Module1', 'Sub A()\r\n    MsgBox "vbe conflict"\r\nEnd Sub\r\n');
    const conflictPull = await sync.pullAll();
    assert.equal(conflictPull.conflicts, 1);
    assert.equal(conflictPull.conflictItems.length, 1);
    assert.ok((await fs.readFile(module1File, 'utf8')).includes('local conflict'));
    assert.equal(sync.getConflicts().length, 1);

    // Force pull overwrites local despite conflict.
    const forced = await sync.pullAll(undefined, { force: true });
    assert.equal(forced.conflicts, 0);
    assert.ok((await fs.readFile(module1File, 'utf8')).includes('vbe conflict'));
    assert.ok((await fs.readFile(module1File, 'utf8')).startsWith(`${header}\r\n`));

    sync.dispose();
    manager.dispose();
  } finally {
    await removeTempDir(dir);
  }
});

test('VbeSyncManager synchronizes .frm design block with the VBE Form Designer', async () => {
  const dir = await makeTempDir();
  try {
    const formCode = 'Private Sub Command1_Click()\r\n    MsgBox "Run"\r\nEnd Sub\r\n';
    const designer: VbeFormDesignerSnapshot = {
      project: 'Book1',
      component: 'UserForm1',
      caption: 'MyForm',
      widthPt: 300,
      heightPt: 200,
      designerHash: '',
      controls: [
        {
          name: 'Command1',
          type: 'CommandButton',
          progId: 'Forms.CommandButton.1',
          leftPt: 10,
          topPt: 10,
          widthPt: 60,
          heightPt: 20,
          caption: 'Run',
          visible: true,
          enabled: true,
          tabIndex: 0,
        },
      ],
    };
    const { mock, manager } = await connectMock('Book1', [
      { name: 'UserForm1', kind: 'form', code: formCode, designer },
    ]);
    const sync = new VbeSyncManager(manager, { projectRoot: dir, mode: 'realtime', syncDesigner: true, debounceMs: 20 });
    const pullSummary = await sync.pullAll();
    assert.equal(pullSummary.pulled, 1);
    assert.equal(pullSummary.conflicts, 0);

    const formFile = path.join(dir, 'UserForm1.frm');
    const formUri = pathToFileURL(formFile).href;
    const initial = await fs.readFile(formFile, 'utf8');
    assert.ok(initial.includes('Begin VB.CommandButton Command1'));
    assert.ok(initial.includes('Caption         =   "MyForm"'));
    assert.ok(initial.includes('Caption         =   "Run"'));
    assert.ok(initial.includes('Private Sub Command1_Click()'));

    // Local .frm design edit -> pushed into VBE Form Designer via setFormControl.
    const editedLocal = initial
      .replace('Caption         =   "MyForm"', 'Caption         =   "RenamedForm"')
      .replace('Caption         =   "Run"', 'Caption         =   "Execute"');
    await fs.writeFile(formFile, editedLocal, 'utf8');
    const pushResult = await sync.syncFile(formUri);
    assert.equal(pushResult.action, 'pushed');
    const snapshotAfterPush = await mock.getFormDesigner('Book1', 'UserForm1');
    assert.equal(snapshotAfterPush.caption, 'RenamedForm');
    assert.equal(snapshotAfterPush.controls[0]!.caption, 'Execute');
    assert.ok(mock.setFormControlCalls.some(call => call.controlName === '__FORM__' && call.properties['caption'] === 'RenamedForm'));
    assert.ok(mock.setFormControlCalls.some(call => call.controlName === 'Command1' && call.properties['caption'] === 'Execute'));

    // In-sync again -> no additional VBE writes.
    const callsAfterPush = mock.setFormControlCalls.length;
    assert.equal((await sync.syncFile(formUri)).action, 'inSync');
    assert.equal(mock.setFormControlCalls.length, callsAfterPush);

    // VBE designer change via poll -> local .frm design block updated, code preserved.
    const updatedSnapshot = await mock.setFormControl('Book1', 'UserForm1', '__FORM__', { caption: 'FromVbe' });
    mock.queueChange({
      kind: 'designerChanged',
      project: 'Book1',
      component: 'UserForm1',
      componentKind: 'form',
      designerHash: updatedSnapshot.designerHash,
    });
    await manager.pollOnce();
    await sync.whenIdle();
    const afterVbe = await fs.readFile(formFile, 'utf8');
    assert.ok(afterVbe.includes('Caption         =   "FromVbe"'));
    assert.ok(afterVbe.includes('Private Sub Command1_Click()'));
    assert.ok(afterVbe.includes('MsgBox "Run"'));

    // Echo suppression: local pulled again, syncing does not push back.
    const setCallsBefore = mock.setFormControlCalls.length;
    assert.equal((await sync.syncFile(formUri)).action, 'inSync');
    assert.equal(mock.setFormControlCalls.length, setCallsBefore);

    sync.dispose();
    manager.dispose();
  } finally {
    await removeTempDir(dir);
  }
});

test('PowerShellVbeTransport reports non-Windows platform guard or script presence', () => {
  if (process.platform === 'win32') {
    // On Windows the real transport is available; its script path must resolve to scripts/vbe-bridge.ps1.
    // Requiring the module lazily avoids spawning a worker in unit tests.
    const bridgeModule = require('../src/vbe/bridge.js') as typeof import('../src/vbe/bridge.js');
    const scriptPath = bridgeModule.resolveBridgeScriptPath();
    assert.ok(/vbe-bridge\.ps1$/i.test(scriptPath));
  } else {
    const bridgeModule = require('../src/vbe/bridge.js') as typeof import('../src/vbe/bridge.js');
    assert.throws(() => new bridgeModule.PowerShellVbeTransport(), /only supported on Windows|仅在 Windows/);
  }
});

test('VbeSyncManager .frm sync preserves extra designer data and skips unchanged pullAll writes', async () => {
  const dir = await makeTempDir();
  try {
    const formText = [
      'VERSION 5.00',
      'Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm1 ',
      '   Caption         =   "MyForm"',
      '   ClientHeight    =   4000',
      '   ClientLeft      =   30',
      '   ClientTop       =   390',
      '   ClientWidth     =   6000',
      '   OleObjectBlob   =   "UserForm1.frx":0000',
      '   Picture         =   "UserForm1.frx":0010',
      '   StartUpPosition =   1  \'CenterOwner',
      '   Begin VB.CommandButton Command1',
      '      Caption         =   "Run"',
      '      Height          =   400',
      '      Left            =   200',
      '      OleObjectBlob   =   "UserForm1.frx":0020',
      '      Picture         =   "UserForm1.frx":0030',
      '      SpecialEffect   =   3',
      '      TabIndex        =   0',
      '      Top             =   200',
      '      UnknownProp     =   "keep-me"',
      '      Width           =   1200',
      '      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} ',
      '         Name            =   "MS Sans Serif"',
      '         Size            =   8.25',
      '         Charset         =   0',
      '         Weight          =   400',
      '         Underline       =   0   \'False',
      '         Italic          =   0   \'False',
      '         Strikethrough   =   0   \'False',
      '      EndProperty',
      '   End',
      '   Begin VB.Frame Frame1',
      '      Caption         =   "Container"',
      '      Height          =   1600',
      '      Left            =   2000',
      '      TabIndex        =   1',
      '      Top             =   400',
      '      Width           =   2400',
      '      Begin VB.CommandButton InnerButton',
      '         Caption         =   "Nested"',
      '         Height          =   300',
      '         Left            =   100',
      '         Top             =   100',
      '         Width           =   800',
      '      End',
      '   End',
      'End',
      'Attribute VB_Name = "UserForm1"',
      'Attribute VB_GlobalNameSpace = False',
      'Attribute VB_Creatable = False',
      'Attribute VB_PredeclaredId = True',
      'Attribute VB_Exposed = False',
      '',
      'Private Sub Command1_Click()',
      '    MsgBox "Run"',
      'End Sub',
    ].join('\r\n');
    const body = stripVbeHeaders(formText);
    const designer: VbeFormDesignerSnapshot = {
      project: 'Book1',
      component: 'UserForm1',
      caption: 'MyForm',
      widthPt: 300,
      heightPt: 200,
      designerHash: '',
      controls: [
        {
          name: 'Command1',
          type: 'CommandButton',
          progId: 'Forms.CommandButton.1',
          leftPt: 10,
          topPt: 10,
          widthPt: 60,
          heightPt: 20,
          caption: 'Run',
          visible: true,
          enabled: true,
          tabIndex: 0,
          fontName: 'MS Sans Serif',
          fontSize: 8.25,
          fontBold: false,
          fontItalic: false,
        },
        {
          name: 'Frame1',
          type: 'Frame',
          progId: 'Forms.Frame.1',
          leftPt: 100,
          topPt: 20,
          widthPt: 120,
          heightPt: 80,
          caption: 'Container',
          visible: true,
          enabled: true,
          tabIndex: 1,
        },
      ],
    };
    const { mock, manager } = await connectMock('Book1', [
      { name: 'UserForm1', kind: 'form', code: body, designer },
    ]);
    const formFile = path.join(dir, 'UserForm1.frm');
    await fs.writeFile(formFile, formText, 'utf8');

    const writes: string[] = [];
    const innerHost = new DefaultVbeSyncHost();
    const host: VbeSyncHost = {
      readText: uri => innerHost.readText(uri),
      writeText: async (uri, text) => {
        writes.push(text);
        await innerHost.writeText(uri, text);
      },
    };
    const sync = new VbeSyncManager(manager, { projectRoot: dir, mode: 'manual', syncDesigner: true, host });

    const firstPull = await sync.pullAll();
    assert.equal(firstPull.conflicts, 0);
    assert.equal(writes.length, 0, 'unchanged code and designer must not rewrite the .frm file');
    assert.equal(await fs.readFile(formFile, 'utf8'), formText);

    await mock.setFormControl('Book1', 'UserForm1', '__FORM__', { caption: 'FromVbe' });
    await mock.setFormControl('Book1', 'UserForm1', 'Command1', {
      caption: 'Execute',
      backColor: 0x000000ff,
    });
    const secondPull = await sync.pullAll();
    assert.equal(secondPull.conflicts, 0);
    assert.equal(writes.length, 1);
    const updated = await fs.readFile(formFile, 'utf8');
    assert.ok(updated.includes('Caption         =   "FromVbe"'));
    assert.ok(updated.includes('Caption         =   "Execute"'));
    assert.ok(updated.includes('OleObjectBlob   =   "UserForm1.frx":0000'));
    assert.ok(updated.includes('OleObjectBlob   =   "UserForm1.frx":0020'));
    assert.ok(updated.includes('Picture         =   "UserForm1.frx":0010'));
    assert.ok(updated.includes('Picture         =   "UserForm1.frx":0030'));
    assert.ok(updated.includes('SpecialEffect   =   3'));
    assert.ok(updated.includes('UnknownProp     =   "keep-me"'));
    assert.ok(updated.includes('BeginProperty Font'));
    assert.ok(updated.includes('Name            =   "MS Sans Serif"'));
    assert.ok(updated.includes('Begin VB.CommandButton InnerButton'));
    assert.ok(updated.includes('Caption         =   "Nested"'));
    assert.ok(/BackColor\s*=\s+&H000000FF&/i.test(updated));
    assert.ok(updated.includes('Private Sub Command1_Click()'));
    assert.ok(updated.includes('MsgBox "Run"'));

    sync.dispose();
    manager.dispose();
  } finally {
    await removeTempDir(dir);
  }
});

test('VbeSyncManager migrates mappings, conflicts, designer state and pending timers on component rename', async () => {
  const dir = await makeTempDir();
  try {
    const codeV1 = 'Sub Work()\r\n    MsgBox "v1"\r\nEnd Sub\r\n';
    const { mock, manager } = await connectMock('Book1', [
      { name: 'Module1', kind: 'standard', code: codeV1 },
    ]);
    const file = path.join(dir, 'Module1.bas');
    const uri = pathToFileURL(file).href;
    const header = 'Attribute VB_Name = "Module1"';
    await fs.writeFile(file, `${header}\r\n${codeV1}`, 'utf8');

    const sync = new VbeSyncManager(manager, { projectRoot: dir, mode: 'manual', debounceMs: 25, syncDesigner: false });
    const renameEvents: Array<{ project: string; oldName: string; newName: string }> = [];
    const subscription = manager.onDidRenameComponent(event => renameEvents.push(event));

    assert.equal((await sync.syncFile(uri)).action, 'inSync');
    const originalMapping = sync.getMapping('Book1', 'Module1');
    assert.ok(originalMapping);

    // Create a conflict under the old component name.
    const localV2 = 'Sub Work()\r\n    MsgBox "local"\r\nEnd Sub';
    const vbeV2 = 'Sub Work()\r\n    MsgBox "vbe"\r\nEnd Sub\r\n';
    await fs.writeFile(file, `${header}\r\n${localV2}`, 'utf8');
    mock.setRawCode('Book1', 'Module1', vbeV2);
    assert.equal((await sync.syncFile(uri)).action, 'conflict');
    assert.equal(sync.getConflicts().length, 1);

    await manager.renameComponent('Book1', 'Module1', 'Renamed');
    assert.deepEqual(renameEvents, [{ project: 'Book1', oldName: 'Module1', newName: 'Renamed' }]);
    assert.equal(sync.getMapping('Book1', 'Module1'), undefined);
    const renamedMapping = sync.getMapping('Book1', 'Renamed');
    assert.ok(renamedMapping);
    assert.equal(renamedMapping.component, 'Renamed');
    assert.equal(renamedMapping.vbeUri, buildVbeUri('Book1', 'Renamed', 'standard'));
    assert.equal(renamedMapping.localUri, originalMapping.localUri);
    const conflicts = sync.getConflicts();
    assert.equal(conflicts.length, 1);
    assert.equal(conflicts[0]!.component, 'Renamed');

    // Resolving the migrated conflict also works against the new component name.
    await sync.resolveConflict('Book1', 'Renamed', 'vbe');
    assert.equal(sync.getConflicts().length, 0);
    assert.ok((await fs.readFile(file, 'utf8')).includes('MsgBox "vbe"'));
    assert.equal(sync.getMapping('Book1', 'Renamed')!.lastDirection, 'vbeToLocal');

    // Pending realtime debounce timer created before rename resolves the migrated mapping.
    sync.setMode('realtime');
    const localFinal = 'Sub Work()\r\n    MsgBox "final local"\r\nEnd Sub';
    await fs.writeFile(file, `${header}\r\n${localFinal}`, 'utf8');
    sync.notifyLocalChange(uri, 'change');
    await manager.renameComponent('Book1', 'Renamed', 'Final');
    assert.equal(sync.getMapping('Book1', 'Renamed'), undefined);
    assert.ok(sync.getMapping('Book1', 'Final'));
    await wait(90);
    assert.equal(mock.getCode('Book1', 'Final'), localFinal);
    assert.equal(sync.getMapping('Book1', 'Final')!.lastDirection, 'localToVbe');
    assert.equal(sync.getMapping('Book1', 'Final')!.component, 'Final');

    subscription.dispose();
    sync.dispose();
    manager.dispose();
  } finally {
    await removeTempDir(dir);
  }
});

test('DefaultVbeSyncHost propagates open-editor write failures without disk fallback', async () => {
  const dir = await makeTempDir();
  try {
    const target = path.join(dir, 'Module1.bas');
    const uri = pathToFileURL(target).href;
    await fs.writeFile(target, 'original', 'utf8');
    let saveCalls = 0;
    let saveResult: boolean | Error = true;
    let applyResult: boolean | Error = true;
    let fsWriteCalls = 0;
    const document = {
      uri: fakeUri(uri),
      isUntitled: false,
      getText: () => 'original',
      positionAt: (offset: number) => offset,
      save: async () => {
        saveCalls++;
        if (saveResult instanceof Error) {
          throw saveResult;
        }
        return saveResult;
      },
    };
    class MockRange {
      constructor(public readonly start: unknown, public readonly end: unknown) {}
    }
    class MockWorkspaceEdit {
      replace(): void {
        // recorded edits are not needed for this test
      }
    }
    const mockVscode = {
      workspace: {
        textDocuments: [document],
        applyEdit: async () => {
          if (applyResult instanceof Error) {
            throw applyResult;
          }
          return applyResult;
        },
        fs: {
          writeFile: async () => {
            fsWriteCalls++;
          },
        },
      },
      WorkspaceEdit: MockWorkspaceEdit,
      Range: MockRange,
      Uri: { parse: (value: string) => fakeUri(value) },
    };
    const host = new DefaultVbeSyncHost(mockVscode as unknown as typeof import('vscode'));

    applyResult = false;
    await assert.rejects(host.writeText(uri, 'updated-1'), /无法应用/);
    assert.equal(fsWriteCalls, 0);
    assert.equal(saveCalls, 0);
    assert.equal(await fs.readFile(target, 'utf8'), 'original');

    applyResult = true;
    saveResult = false;
    await assert.rejects(host.writeText(uri, 'updated-2'), /无法保存/);
    assert.equal(fsWriteCalls, 0);
    assert.equal(saveCalls, 1);
    assert.equal(await fs.readFile(target, 'utf8'), 'original');

    saveResult = new Error('disk full');
    await assert.rejects(host.writeText(uri, 'updated-3'), /disk full/);
    assert.equal(fsWriteCalls, 0);
    assert.equal(saveCalls, 2);
    assert.equal(await fs.readFile(target, 'utf8'), 'original');
  } finally {
    await removeTempDir(dir);
  }
});
