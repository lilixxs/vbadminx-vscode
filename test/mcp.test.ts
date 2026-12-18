import { test, type TestContext } from 'node:test';
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { promises as fs } from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
import {
  MCP_TOOLS,
  McpRouter,
  createExtensionMcpBackend,
  startMcpBridge,
  updateControlInFormText,
  type JsonRpcFailure,
  type JsonRpcResponse,
  type McpToolBackend,
} from '../src/mcpBridge.js';
import { createVbadminxApi } from '../src/api.js';
import { buildVbeUri, computeVbeHash, type VbeBridgeTransport, type VbeFormDesignerSnapshot, type VbeProjectInfo } from '../src/vbe/types.js';
import { createOfflineMcpRouter, normalizeBridgeUrl, parseServerArgs } from '../src/mcpServer.js';

const TEMP_BASE = path.join(os.tmpdir(), 'opencode');

function request(id: number, method: string, params?: unknown): Record<string, unknown> {
  return params === undefined
    ? { jsonrpc: '2.0', id, method }
    : { jsonrpc: '2.0', id, method, params };
}

function expectResult(response: JsonRpcResponse | JsonRpcResponse[] | null): any {
  assert.ok(response && !Array.isArray(response), `应返回单个 JSON-RPC 响应，实际：${JSON.stringify(response)}`);
  assert.ok('result' in response, `应返回 result，实际：${JSON.stringify(response)}`);
  return response.result;
}

function expectFailure(response: JsonRpcResponse | JsonRpcResponse[] | null): JsonRpcFailure['error'] {
  assert.ok(response && !Array.isArray(response), `应返回单个 JSON-RPC 错误，实际：${JSON.stringify(response)}`);
  assert.ok('error' in response, `应返回 error，实际：${JSON.stringify(response)}`);
  return response.error;
}

function toolPayload(response: JsonRpcResponse | JsonRpcResponse[] | null): any {
  const result = expectResult(response);
  assert.equal(result.isError, false, `工具调用意外失败：${JSON.stringify(result)}`);
  assert.ok(Array.isArray(result.content) && result.content.length > 0);
  const text = result.content[0]?.text;
  assert.equal(typeof text, 'string');
  return JSON.parse(text);
}

function toolErrorText(response: JsonRpcResponse | JsonRpcResponse[] | null): string {
  const result = expectResult(response);
  assert.equal(result.isError, true);
  assert.ok(Array.isArray(result.content) && result.content.length > 0);
  const text = result.content[0]?.text;
  assert.equal(typeof text, 'string');
  return text;
}

async function callTool(router: McpRouter, name: string, args: Record<string, unknown> = {}): Promise<JsonRpcResponse | JsonRpcResponse[] | null> {
  return await router.handle(request(1, 'tools/call', { name, arguments: args }));
}

function mockBackend(overrides: Partial<McpToolBackend> = {}): McpToolBackend {
  const backend: McpToolBackend = {
    async getProjectTree() {
      return {
        projects: [{
          name: 'Demo',
          root: '/tmp/demo',
          errors: [],
          modules: [{
            name: 'Demo',
            kind: 'standard',
            uri: 'file:///tmp/demo/Demo.bas',
            relativePath: 'Demo.bas',
            lineCount: 3,
          }],
        }],
      };
    },
    async readModule(args) {
      return {
        project: args.project ?? 'Demo',
        name: args.module,
        kind: 'standard',
        uri: 'file:///tmp/demo/Demo.bas',
        relativePath: 'Demo.bas',
        code: 'Public Sub Hello()\nEnd Sub\n',
        lineCount: 2,
      };
    },
    async writeModule(args) {
      return {
        project: args.project ?? 'Demo',
        name: args.module,
        uri: 'file:///tmp/demo/Demo.bas',
        codeHash: 'deadbeef',
        bytes: Buffer.byteLength(args.code, 'utf8'),
        changed: true,
      };
    },
    async formatModule(args) {
      return {
        project: args.project ?? 'Demo',
        module: args.module,
        uri: 'file:///tmp/demo/Demo.bas',
        code: 'formatted',
        changed: true,
        written: args.write === true,
      };
    },
    async getDiagnostics() {
      return { diagnostics: [], total: 0, truncated: false };
    },
    async searchSymbols(args) {
      return {
        query: args.query,
        symbols: [{
          name: 'Hello',
          kind: 'sub',
          kindNumber: 6,
          uri: 'file:///tmp/demo/Demo.bas',
          project: 'Demo',
          line: 1,
          character: 12,
        }],
        total: 1,
        truncated: false,
      };
    },
    async findReferences() {
      return {
        references: [{ uri: 'file:///tmp/demo/Demo.bas', line: 1, character: 12 }],
        total: 1,
      };
    },
    async runMacro(args) {
      return { ok: true, value: `macro:${args.procedure}` };
    },
    async evaluateImmediate(args) {
      return { ok: true, output: args.expression };
    },
    async getFormDesign(args) {
      return {
        project: args.project ?? 'Demo',
        module: args.module,
        uri: 'file:///tmp/demo/Form1.frm',
        design: { root: undefined },
      };
    },
    async updateFormControl(args) {
      return { updated: true, controlName: args.controlName };
    },
    async syncVbe(args) {
      return { action: args.action ?? 'status', connected: false };
    },
  };
  return { ...backend, ...overrides };
}

interface WorkspaceFixture {
  root: string;
  projectName: string;
  demoUri: string;
  callerUri: string;
  formUri: string;
}

async function makeWorkspace(t: TestContext): Promise<WorkspaceFixture> {
  await fs.mkdir(TEMP_BASE, { recursive: true });
  const root = await fs.mkdtemp(path.join(TEMP_BASE, 'vba-mcp-'));
  t.after(async () => { await fs.rm(root, { recursive: true, force: true }); });
  const write = async (relative: string, content: string): Promise<void> => {
    const target = path.join(root, relative);
    await fs.mkdir(path.dirname(target), { recursive: true });
    await fs.writeFile(target, content, 'utf8');
  };
  const projectName = 'McpDemo';
  await write('vba-project.json', JSON.stringify({ name: projectName, host: 'Excel', targetBits: 64 }));
  await write('Demo.bas', [
    'Option Explicit',
    'Public Function AddNumbers(ByVal value As Long) As Long',
    '    AddNumbers = value + 1',
    'End Function',
    '',
  ].join('\n'));
  await write('Caller.bas', [
    'Option Explicit',
    'Public Sub CallIt()',
    '    Dim result As Long',
    '    result = AddNumbers(3)',
    '    missingValue = 1',
    'End Sub',
    '',
  ].join('\n'));
  await write('Form1.frm', [
    'VERSION 5.00',
    'Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Form1',
    '   Caption = "Test Form"',
    '   ClientWidth = 300',
    '   Begin MSForms.CommandButton Command1',
    '      Caption = "OK"',
    '   End',
    'End',
    'Attribute VB_Name = "Form1"',
    'Option Explicit',
    '',
  ].join('\n'));
  return {
    root,
    projectName,
    demoUri: pathToFileURL(path.join(root, 'Demo.bas')).href,
    callerUri: pathToFileURL(path.join(root, 'Caller.bas')).href,
    formUri: pathToFileURL(path.join(root, 'Form1.frm')).href,
  };
}

// ---------------------------------------------------------------------------
// 1. MCP JSON-RPC 2.0 协议生命周期
// ---------------------------------------------------------------------------

test('MCP JSON-RPC 2.0：initialize、tools、resources、通知与错误码', async () => {
  const router = new McpRouter(mockBackend());
  const initialize = expectResult(await router.handle(request(1, 'initialize', {
    protocolVersion: '2025-03-26',
    capabilities: {},
    clientInfo: { name: 'test-client', version: '1.0' },
  })));
  assert.equal(initialize.protocolVersion, '2025-03-26');
  assert.equal(initialize.serverInfo.name, 'vbadminx-mcp');
  assert.ok(initialize.capabilities.tools);
  assert.ok(initialize.capabilities.resources);

  assert.equal(await router.handle({ jsonrpc: '2.0', method: 'notifications/initialized' }), null);
  assert.deepEqual(expectResult(await router.handle(request(2, 'ping'))), {});

  const tools = expectResult(await router.handle(request(3, 'tools/list'))).tools as Array<{ name: string; description: string; inputSchema: unknown }>;
  const names = tools.map(tool => tool.name);
  for (const required of [
    'vba_get_project_tree',
    'vba_read_module',
    'vba_write_module',
    'vba_get_diagnostics',
    'vba_search_symbols',
    'vba_find_references',
    'vba_run_macro',
    'vba_evaluate_immediate',
    'vba_get_form_design',
    'vba_update_form_control',
    'vba_sync_vbe',
  ]) {
    assert.ok(names.includes(required), `应暴露工具 ${required}`);
  }
  assert.ok(tools.every(tool => tool.description && tool.inputSchema));
  assert.equal(MCP_TOOLS.length, tools.length);

  const resources = expectResult(await router.handle(request(4, 'resources/list'))).resources as Array<{ uri: string }>;
  const uris = resources.map(resource => resource.uri);
  assert.ok(uris.includes('vba://projects'));
  assert.ok(uris.includes('vba://module/Demo/Demo'));

  const templates = expectResult(await router.handle(request(5, 'resources/templates/list'))).resourceTemplates as Array<{ uriTemplate: string }>;
  assert.ok(templates.some(template => template.uriTemplate === 'vba://module/{project}/{name}'));

  const projectsResource = expectResult(await router.handle(request(6, 'resources/read', { uri: 'vba://projects' })));
  const projectsText = projectsResource.contents[0].text as string;
  assert.equal(JSON.parse(projectsText).projects[0].name, 'Demo');

  const moduleResource = expectResult(await router.handle(request(7, 'resources/read', { uri: 'vba://module/Demo/Demo' })));
  assert.match(moduleResource.contents[0].text, /Public Sub Hello/);
  assert.equal(moduleResource.contents[0].mimeType, 'text/plain');

  const search = expectResult(await router.handle(request(8, 'tools/call', {
    name: 'vba_search_symbols',
    arguments: { query: 'Hel' },
  })));
  assert.equal(search.isError, false);
  assert.equal(JSON.parse(search.content[0].text).symbols[0].name, 'Hello');

  const macro = toolPayload(await callTool(router, 'vba_run_macro', {
    project: 'Demo', component: 'Demo', procedure: 'Main',
  }));
  assert.equal(macro.value, 'macro:Main');

  assert.equal(expectFailure(await router.handle(request(9, 'unknown/method'))).code, -32601);
  assert.equal(expectFailure(await router.handle(request(10, 'tools/call', {}))).code, -32602);
  assert.equal(expectFailure(await router.handle(request(11, 'tools/call', { name: 'no_such_tool', arguments: {} }))).code, -32602);
  assert.equal(expectFailure(await router.handle(request(12, 'tools/call', { name: 'vba_read_module', arguments: {} }))).code, -32602);
  assert.equal(expectFailure(await router.handle(request(13, 'tools/call', { name: 'vba_get_project_tree', arguments: { extra: true } }))).code, -32602);
  assert.equal(expectFailure(await router.handle(request(14, 'resources/read', { uri: 'vba://missing' }))).code, -32602);
  assert.equal(expectFailure(await router.handle({ jsonrpc: '1.0', id: 15, method: 'ping' })).code, -32600);
  assert.equal(expectFailure(await router.handle(null)).code, -32600);
  assert.equal(await router.handle({ jsonrpc: '2.0', method: 'unknown/notification' }), null);

  const batch = await router.handle([
    request(20, 'ping'),
    { jsonrpc: '2.0', method: 'notifications/initialized' },
  ]);
  assert.ok(Array.isArray(batch));
  assert.equal(batch.length, 1);
  assert.equal(batch[0]!.id, 20);
});

test('MCP 工具调用前执行信任守卫，工具执行错误返回 isError 结果', async () => {
  const guarded = new McpRouter(mockBackend(), {
    guard: () => { throw new Error('工作区未受信任'); },
  });
  const blockedText = toolErrorText(await callTool(guarded, 'vba_get_project_tree'));
  assert.match(blockedText, /工作区未受信任/);

  const failing = new McpRouter(mockBackend({
    async readModule() { throw new Error('文件不存在'); },
  }));
  const failedText = toolErrorText(await callTool(failing, 'vba_read_module', { module: 'Missing' }));
  assert.match(failedText, /文件不存在/);
});

// ---------------------------------------------------------------------------
// 2. 离线工作区独立 MCP 服务器
// ---------------------------------------------------------------------------

test('独立离线 MCP：工程树、模块读写、诊断、符号、引用与窗体设计', async (t) => {
  const workspace = await makeWorkspace(t);
  const router = createOfflineMcpRouter(workspace.root);

  const tree = toolPayload(await callTool(router, 'vba_get_project_tree'));
  assert.equal(tree.projects.length, 1);
  const project = tree.projects[0];
  assert.equal(project.name, workspace.projectName);
  const moduleNames = project.modules.map((item: { relativePath: string }) => item.relativePath);
  assert.deepEqual(moduleNames.sort(), ['Caller.bas', 'Demo.bas', 'Form1.frm']);
  const kinds = new Map(project.modules.map((item: { relativePath: string; kind: string }) => [item.relativePath, item.kind]));
  assert.equal(kinds.get('Demo.bas'), 'standard');
  assert.equal(kinds.get('Form1.frm'), 'form');

  const read = toolPayload(await callTool(router, 'vba_read_module', {
    project: workspace.projectName,
    module: 'Demo',
  }));
  assert.match(read.code, /AddNumbers/);
  assert.equal(read.uri, workspace.demoUri);

  const readByPath = toolPayload(await callTool(router, 'vba_read_module', { module: 'caller.bas' }));
  assert.match(readByPath.code, /missingValue/);
  assert.equal(readByPath.uri, workspace.callerUri);

  const diagnostics = toolPayload(await callTool(router, 'vba_get_diagnostics', { project: workspace.projectName }));
  assert.ok(
    diagnostics.diagnostics.some((item: { module?: string; code?: string; message: string }) =>
      item.module === 'Caller' && item.code === 'undeclared' && item.message.includes('missingValue')),
    `应报告 undeclared，实际：${JSON.stringify(diagnostics)}`,
  );
  assert.equal(diagnostics.truncated, false);

  const symbols = toolPayload(await callTool(router, 'vba_search_symbols', { query: 'AddNumbers', project: workspace.projectName }));
  assert.ok(symbols.total >= 1);
  assert.ok(symbols.symbols.some((symbol: { name: string; uri: string; kind: string }) =>
    symbol.name === 'AddNumbers' && symbol.uri === workspace.demoUri && symbol.kind === 'function'));

  const references = toolPayload(await callTool(router, 'vba_find_references', {
    uri: workspace.callerUri,
    line: 3,
    character: 15,
  }));
  assert.ok(references.total >= 2, `应找到声明与调用引用：${JSON.stringify(references)}`);
  assert.ok(references.references.some((item: { uri: string; isDeclaration?: boolean }) =>
    item.uri === workspace.demoUri && item.isDeclaration === true));
  assert.ok(references.references.some((item: { uri: string }) => item.uri === workspace.callerUri));

  const form = toolPayload(await callTool(router, 'vba_get_form_design', {
    project: workspace.projectName,
    module: 'Form1',
  }));
  assert.equal(form.inferred, false);
  assert.equal(form.design.root.name, 'Form1');
  assert.equal(form.design.root.type, 'UserForm');
  assert.ok(form.design.root.children.some((control: { name: string; type: string; properties: Record<string, string> }) =>
    control.name === 'Command1' && control.type === 'CommandButton' && control.properties.Caption === 'OK'));

  const updatedForm = toolPayload(await callTool(router, 'vba_update_form_control', {
    module: 'Form1',
    controlName: 'Command1',
    properties: { Caption: 'Launch', Left: 40 },
  }));
  assert.equal(updatedForm.updated, true);
  assert.deepEqual(updatedForm.changedProperties, ['Caption']);
  assert.deepEqual(updatedForm.addedProperties, ['Left']);
  const updatedControl = updatedForm.design.root.children.find((control: { name: string }) => control.name === 'Command1');
  assert.equal(updatedControl.properties.Caption, 'Launch');
  assert.equal(updatedControl.properties.Left, '40');
  const formText = await fs.readFile(new URL(workspace.formUri), 'utf8');
  assert.match(formText, /Caption = "Launch"/);
  assert.match(formText, /Left = 40/);
  assert.match(formText, /End\s*\r?\nAttribute VB_Name = "Form1"/, '设计段之外的文本保持不变');

  const newCode = [
    'Option Explicit',
    'Public Sub CallIt()',
    '    Dim result As Long',
    '    result = AddNumbers(3)',
    "    ' updated by MCP",
    'End Sub',
    '',
  ].join('\n');
  const written = toolPayload(await callTool(router, 'vba_write_module', {
    module: 'Caller',
    code: newCode,
  }));
  assert.equal(written.changed, true);
  assert.equal(await fs.readFile(new URL(workspace.callerUri), 'utf8'), newCode);
  const reread = toolPayload(await callTool(router, 'vba_read_module', { module: 'Caller' }));
  assert.match(reread.code, /updated by MCP/);

  const formatted = toolPayload(await callTool(router, 'vba_format_module', { module: 'Caller' }));
  assert.equal(typeof formatted.code, 'string');
  assert.equal(formatted.written, false);
  assert.match(await fs.readFile(new URL(workspace.callerUri), 'utf8'), /updated by MCP/);

  const moduleResource = expectResult(await router.handle(request(1, 'resources/read', { uri: 'vba://module/McpDemo/Demo' })));
  assert.match(moduleResource.contents[0].text, /AddNumbers/);

  const missing = toolErrorText(await callTool(router, 'vba_read_module', { module: 'Missing' }));
  assert.match(missing, /找不到模块/);
  const offlineMacro = toolErrorText(await callTool(router, 'vba_run_macro', {
    project: workspace.projectName,
    component: 'Caller',
    procedure: 'CallIt',
  }));
  assert.match(offlineMacro, /未连接 VBE/);
});

test('独立 MCP 可作为 stdio 子进程运行（换行分隔 JSON-RPC）', async (t) => {
  const workspace = await makeWorkspace(t);
  const script = path.resolve(__dirname, '..', 'src', 'mcpServer.js');
  const input = [
    JSON.stringify(request(1, 'initialize', { protocolVersion: '2025-03-26', capabilities: {} })),
    JSON.stringify({ jsonrpc: '2.0', method: 'notifications/initialized' }),
    JSON.stringify(request(2, 'tools/call', { name: 'vba_get_project_tree', arguments: {} })),
    JSON.stringify(request(3, 'tools/call', { name: 'vba_read_module', arguments: { module: 'Demo' } })),
    '',
  ].join('\n');

  const result = await new Promise<{ code: number | null; stdout: string; stderr: string }>((resolve, reject) => {
    const child = spawn(process.execPath, [script, '--workspace', workspace.root], {
      cwd: process.cwd(),
      stdio: ['pipe', 'pipe', 'pipe'],
    });
    let stdout = '';
    let stderr = '';
    const timer = setTimeout(() => {
      child.kill();
      reject(new Error(`stdio MCP 服务器超时。stdout=${stdout.slice(0, 500)} stderr=${stderr.slice(0, 500)}`));
    }, 15000);
    child.stdout.setEncoding('utf8');
    child.stderr.setEncoding('utf8');
    child.stdout.on('data', chunk => { stdout += chunk; });
    child.stderr.on('data', chunk => { stderr += chunk; });
    child.on('error', error => { clearTimeout(timer); reject(error); });
    child.on('close', code => { clearTimeout(timer); resolve({ code, stdout, stderr }); });
    child.stdin.end(input, 'utf8');
  });

  assert.equal(result.code, 0, `stderr: ${result.stderr}`);
  const lines = result.stdout.split(/\r?\n/).map(line => line.trim()).filter(Boolean);
  assert.equal(lines.length, 3, `stdout 应只含 3 条 JSON-RPC 响应：${result.stdout}`);
  const responses = lines.map(line => JSON.parse(line) as JsonRpcResponse);
  assert.equal(responses[0]!.id, 1);
  assert.equal((expectResult(responses[0]!) as { serverInfo: { name: string } }).serverInfo.name, 'vbadminx-mcp');
  assert.equal(responses[1]!.id, 2);
  const projectTree = (expectResult(responses[1]!) as { content: Array<{ text: string }> }).content[0]!.text;
  assert.equal(JSON.parse(projectTree).projects[0].name, workspace.projectName);
  assert.equal(responses[2]!.id, 3);
  const moduleText = (expectResult(responses[2]!) as { content: Array<{ text: string }> }).content[0]!.text;
  assert.match(JSON.parse(moduleText).code, /AddNumbers/);
});

// ---------------------------------------------------------------------------
// 3. 本地 HTTP Streamable MCP 桥与 bearer 认证
// ---------------------------------------------------------------------------

test('HTTP MCP 桥：未认证 401，有效 bearer 可完成 initialize / tools/call / bridge', async (t) => {
  const token = 'bridge-test-token';
  const bridge = await startMcpBridge({
    backend: mockBackend(),
    token,
    guard: () => {},
    registerProvider: false,
  });
  t.after(async () => { await bridge.dispose(); });
  assert.equal(bridge.url, `http://127.0.0.1:${bridge.port}/mcp`);
  assert.equal(bridge.host, '127.0.0.1');

  const post = async (url: string, body: unknown, authToken?: string): Promise<Response> => {
    const headers: Record<string, string> = { 'Content-Type': 'application/json', Accept: 'application/json' };
    if (authToken !== undefined) { headers.Authorization = `Bearer ${authToken}`; }
    return await fetch(url, {
      method: 'POST',
      headers,
      body: typeof body === 'string' ? body : JSON.stringify(body),
    });
  };

  const health = await fetch(bridge.healthUrl);
  assert.equal(health.status, 200);
  const healthJson = await health.json() as { ok: boolean; name: string; tools: string[] };
  assert.equal(healthJson.ok, true);
  assert.equal(healthJson.name, 'vbadminx-mcp');
  assert.ok(healthJson.tools.includes('vba_get_project_tree'));

  const initializeBody = request(1, 'initialize', { protocolVersion: '2025-03-26', capabilities: {} });

  const noAuth = await post(bridge.url, initializeBody);
  assert.equal(noAuth.status, 401);
  await noAuth.text();

  const wrongAuth = await post(bridge.url, initializeBody, 'wrong-token');
  assert.equal(wrongAuth.status, 401);
  await wrongAuth.text();

  const initialized = await post(bridge.url, initializeBody, token);
  assert.equal(initialized.status, 200);
  const initializedJson = await initialized.json() as JsonRpcResponse;
  const initResult = expectResult(initializedJson) as { protocolVersion: string; serverInfo: { name: string } };
  assert.equal(initResult.protocolVersion, '2025-03-26');
  assert.equal(initResult.serverInfo.name, 'vbadminx-mcp');

  const notification = await post(bridge.url, { jsonrpc: '2.0', method: 'notifications/initialized' }, token);
  assert.equal(notification.status, 202);
  assert.equal(await notification.text(), '');

  const listResponse = await post(bridge.url, request(2, 'tools/list'), token);
  assert.equal(listResponse.status, 200);
  const listJson = await listResponse.json() as JsonRpcResponse;
  const listedNames = (expectResult(listJson) as { tools: Array<{ name: string }> }).tools.map(tool => tool.name);
  assert.ok(listedNames.includes('vba_read_module'));

  const callResponse = await post(bridge.url, request(3, 'tools/call', {
    name: 'vba_read_module',
    arguments: { project: 'Demo', module: 'Demo' },
  }), token);
  assert.equal(callResponse.status, 200);
  const callJson = await callResponse.json() as JsonRpcResponse;
  const callResult = expectResult(callJson);
  assert.equal(callResult.isError, false);
  assert.match(JSON.parse(callResult.content[0].text).code, /Public Sub Hello/);

  const bridgeCall = await post(`http://127.0.0.1:${bridge.port}/bridge`, request(4, 'ping'), token);
  assert.equal(bridgeCall.status, 200);
  assert.deepEqual(expectResult(await bridgeCall.json() as JsonRpcResponse), {});

  const malformed = await post(bridge.url, '{not-json', token);
  assert.equal(malformed.status, 400);
  const malformedJson = await malformed.json() as JsonRpcFailure;
  assert.equal(malformedJson.error.code, -32700);

  const wrongMethod = await fetch(bridge.url);
  assert.equal(wrongMethod.status, 405);
  await wrongMethod.text();

  const info = bridge.getServerInfo();
  assert.equal(info.enabled, true);
  assert.equal(info.running, true);
  assert.equal(info.url, bridge.url);
  await bridge.dispose();
  assert.equal(bridge.getServerInfo().running, false);
});

test('stdio 参数解析与桥接 URL 归一化', () => {
  const parsed = parseServerArgs(['--workspace', 'some-dir', '--bridge-url=http://127.0.0.1:9999', '--token', 't'], {});
  assert.equal(parsed.workspace, path.resolve('some-dir'));
  assert.equal(parsed.bridgeUrl, 'http://127.0.0.1:9999');
  assert.equal(parsed.token, 't');
  const fromEnv = parseServerArgs([], { VBADMINX_BRIDGE_URL: 'http://127.0.0.1:1/mcp', VBADMINX_BRIDGE_TOKEN: 'env-token' });
  assert.equal(fromEnv.bridgeUrl, 'http://127.0.0.1:1/mcp');
  assert.equal(fromEnv.token, 'env-token');
  assert.throws(() => parseServerArgs(['--unknown'], {}), /未知参数/);
  assert.equal(normalizeBridgeUrl('http://127.0.0.1:1234'), 'http://127.0.0.1:1234/mcp');
  assert.equal(normalizeBridgeUrl('http://127.0.0.1:1234/'), 'http://127.0.0.1:1234/mcp');
  assert.equal(normalizeBridgeUrl('http://127.0.0.1:1234/bridge'), 'http://127.0.0.1:1234/bridge');
  assert.throws(() => normalizeBridgeUrl('ftp://127.0.0.1'), /http/);
});

// ---------------------------------------------------------------------------
// 4. 信任守卫、控件注入防护、VBE 路由与 API 工程树
// ---------------------------------------------------------------------------

test('MCP 信任守卫拦截 resources/list 与 resources/read', async () => {
  const guarded = new McpRouter(mockBackend(), {
    guard: () => { throw new Error('工作区未受信任'); },
  });
  const listFailure = expectFailure(await guarded.handle(request(1, 'resources/list')));
  assert.match(listFailure.message, /工作区未受信任/);
  const projectsFailure = expectFailure(await guarded.handle(request(2, 'resources/read', { uri: 'vba://projects' })));
  assert.match(projectsFailure.message, /工作区未受信任/);
  const moduleFailure = expectFailure(await guarded.handle(request(3, 'resources/read', { uri: 'vba://module/Demo/Demo' })));
  assert.match(moduleFailure.message, /工作区未受信任/);
});

test('updateControlInFormText 拒绝换行/空字符注入与非法属性名', () => {
  const source = [
    'VERSION 5.00',
    'Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Form1',
    '   Caption = "Test"',
    '   Begin MSForms.CommandButton Command1',
    '      Caption = "OK"',
    '   End',
    'End',
    '',
  ].join('\n');
  assert.throws(() => updateControlInFormText(source, 'Command1', { Caption: 'OK\r\nEnd' }), /换行|空字符/);
  assert.throws(() => updateControlInFormText(source, 'Command1', { Caption: 'OK\nEnd' }), /换行|空字符/);
  assert.throws(() => updateControlInFormText(source, 'Command1', { Caption: 'OK\0End' }), /换行|空字符/);
  assert.throws(() => updateControlInFormText(source, 'Command1', { 'Caption\r\nEnd': 'x' }), /属性名无效/);
  assert.throws(() => updateControlInFormText(source, 'Command1', { 'Bad Key': 'x' }), /属性名无效/);
  assert.throws(() => updateControlInFormText(source, 'Command1', { '1Bad': 'x' }), /属性名无效/);
  assert.throws(() => updateControlInFormText(source, 'Command1', { End: 'x' }), /属性名无效/);
  assert.throws(() => updateControlInFormText(source, 'Command1', { BeginProperty: 'x' }), /属性名无效/);

  const safe = updateControlInFormText(source, 'Command1', { Caption: 'Say "Hi"', 'Font.Name': 'Arial' });
  const lines = safe.code.split('\n');
  assert.ok(lines.some(line => line.includes('Caption = "Say ""Hi"""')));
  assert.ok(lines.some(line => line.includes('Font.Name = "Arial"')));
  assert.equal(lines.some(line => /^\s*End\s*=/.test(line)), false);
});

test('扩展 MCP 后端：VBE 已连接时路由工程树、模块读写与窗体设计', async () => {
  const liveProjects: VbeProjectInfo[] = [{
    name: 'Book1',
    fileName: 'C:\\Work\\Book1.xlsm',
    protection: 0,
    references: [],
    components: [
      { name: 'Module1', kind: 'standard', vbeType: 1, lineCount: 3, codeHash: computeVbeHash('Sub Old()\nEnd Sub\n') },
      { name: 'Sheet1', kind: 'document', vbeType: 100, lineCount: 5, sheetName: 'Data' },
      { name: 'UserForm1', kind: 'form', vbeType: 3, lineCount: 12 },
    ],
  }];
  let moduleCode = 'Sub Old()\nEnd Sub\n';
  const calls: string[] = [];
  const snapshot: VbeFormDesignerSnapshot = {
    project: 'Book1',
    component: 'UserForm1',
    caption: 'Main',
    widthPt: 200,
    heightPt: 120,
    designerHash: 'design-1',
    controls: [{
      name: 'Command1',
      type: 'CommandButton',
      leftPt: 10,
      topPt: 20,
      widthPt: 60,
      heightPt: 20,
      caption: 'OK',
      visible: true,
      enabled: true,
      tabIndex: 0,
    }],
  };
  let updatedCaption = 'Main';
  const api = {
    vbe: {
      getStatus: () => ({ status: 'connected', connected: true, projects: liveProjects }),
      listProjects: async () => liveProjects,
      getComponentCode: async (project: string, component: string) => {
        calls.push(`get:${project}/${component}`);
        const kind = component === 'Module1' ? 'standard' : component === 'UserForm1' ? 'form' : 'document';
        return { project, component, kind, vbeType: 1, code: moduleCode, codeHash: computeVbeHash(moduleCode) };
      },
      setComponentCode: async (project: string, component: string, code: string) => {
        calls.push(`set:${project}/${component}`);
        moduleCode = code;
        return { codeHash: computeVbeHash(code) };
      },
    },
    forms: {
      getFormDesign: async (project: string, component: string) => {
        calls.push(`form-get:${project}/${component}`);
        return { ...snapshot, caption: updatedCaption };
      },
      updateFormControl: async (project: string, component: string, controlName: string, properties: Record<string, unknown>) => {
        calls.push(`form-update:${project}/${component}/${controlName}`);
        if (typeof properties.Caption === 'string') { updatedCaption = properties.Caption; }
        return { ...snapshot, caption: updatedCaption };
      },
    },
  } as unknown as NonNullable<Parameters<typeof createExtensionMcpBackend>[0]>['api'];
  const router = new McpRouter(createExtensionMcpBackend({ api }));

  const tree = toolPayload(await callTool(router, 'vba_get_project_tree', { project: 'Book1' }));
  assert.equal(tree.projects.length, 1);
  assert.equal(tree.projects[0].name, 'Book1');
  const modules = tree.projects[0].modules as Array<{
    name: string; kind: string; uri: string; relativePath: string; sheetName?: string;
  }>;
  const module1 = modules.find(item => item.name === 'Module1');
  assert.ok(module1);
  assert.equal(module1!.kind, 'standard');
  assert.equal(module1!.uri, 'vbe:/Book1/Module1.bas');
  assert.equal(module1!.relativePath, 'Module1.bas');
  const sheet1 = modules.find(item => item.name === 'Sheet1');
  assert.equal(sheet1?.sheetName, 'Data');
  assert.equal(sheet1?.uri, 'vbe:/Book1/Sheet1.cls');

  const vbeUri = buildVbeUri('Book1', 'Module1', 'standard');
  const readByUri = toolPayload(await callTool(router, 'vba_read_module', { module: vbeUri }));
  assert.equal(readByUri.project, 'Book1');
  assert.equal(readByUri.kind, 'standard');
  assert.match(readByUri.code, /Sub Old/);
  assert.ok(calls.includes('get:Book1/Module1'));

  const readByName = toolPayload(await callTool(router, 'vba_read_module', { module: 'Module1' }));
  assert.match(readByName.code, /Sub Old/);

  const newCode = 'Sub Updated()\nEnd Sub\n';
  const written = toolPayload(await callTool(router, 'vba_write_module', { module: vbeUri, code: newCode }));
  assert.equal(written.codeHash, computeVbeHash(newCode));
  assert.equal(written.changed, true);
  assert.ok(calls.includes('set:Book1/Module1'));

  const form = toolPayload(await callTool(router, 'vba_get_form_design', { module: 'UserForm1' }));
  assert.ok(calls.includes('form-get:Book1/UserForm1'));
  assert.equal(form.kind, 'form');
  assert.equal(form.design.root.name, 'UserForm1');
  assert.equal(form.design.root.properties.Caption, 'Main');
  assert.ok(form.design.root.children.some((control: { name: string; properties: Record<string, string> }) =>
    control.name === 'Command1' && control.properties.Caption === 'OK'));

  const updated = toolPayload(await callTool(router, 'vba_update_form_control', {
    module: 'UserForm1',
    controlName: 'Command1',
    properties: { Caption: 'Launch' },
  }));
  assert.ok(calls.includes('form-update:Book1/UserForm1/Command1'));
  assert.equal(updated.updated, true);
  assert.equal(updated.design.root.properties.Caption, 'Launch');

  const injection = toolErrorText(await callTool(router, 'vba_update_form_control', {
    module: 'UserForm1',
    controlName: 'Command1',
    properties: { Caption: 'x\ny' },
  }));
  assert.match(injection, /换行|空字符/);
});

test('扩展 MCP 后端：显式 VBE transport 可读取与写入 vbe: URI 组件', async () => {
  const liveProjects: VbeProjectInfo[] = [{
    name: 'Book2',
    fileName: 'Book2.xlsm',
    protection: 0,
    references: [],
    components: [{ name: 'TransportMod', kind: 'standard', vbeType: 1, lineCount: 2 }],
  }];
  let code = 'Sub FromTransport()\nEnd Sub\n';
  const transport = {
    listProjects: async () => liveProjects,
    getComponentCode: async (project: string, component: string) => ({
      project, component, kind: 'standard', vbeType: 1, code, codeHash: computeVbeHash(code),
    }),
    setComponentCode: async (_project: string, _component: string, next: string) => {
      code = next;
      return { codeHash: computeVbeHash(next) };
    },
  } as unknown as VbeBridgeTransport;
  const router = new McpRouter(createExtensionMcpBackend({ vbe: transport }));

  const tree = toolPayload(await callTool(router, 'vba_get_project_tree'));
  assert.equal(tree.projects[0].name, 'Book2');
  assert.equal(tree.projects[0].modules[0].uri, 'vbe:/Book2/TransportMod.bas');

  const uri = buildVbeUri('Book2', 'TransportMod', 'standard');
  const read = toolPayload(await callTool(router, 'vba_read_module', { module: uri }));
  assert.match(read.code, /FromTransport/);
  const next = 'Sub TransportUpdated()\nEnd Sub\n';
  const written = toolPayload(await callTool(router, 'vba_write_module', { module: uri, code: next }));
  assert.equal(written.codeHash, computeVbeHash(next));
  assert.equal(code, next);
});

test('createVbadminxApi：language.getProjectTree 使用 vba/projectTree 真实模块并在失败时回退', async () => {
  const calls: string[] = [];
  const api = createVbadminxApi({
    provider: {} as never,
    client: {
      async sendRequest(method: string) {
        calls.push(method);
        if (method === 'vba/projectTree') {
          return {
            projects: [{
              name: 'Book1',
              root: '/work/Book1',
              references: [],
              components: [
                { name: 'Module1', kind: 'standard', uri: 'file:///work/Book1/Module1.bas', procedures: [] },
                { name: 'Sheet1', kind: 'document', uri: 'file:///work/Book1/Sheet1.cls', sheetName: 'Data', procedures: [] },
                { name: 'UserForm1', kind: 'form', uri: 'file:///work/Book1/UserForm1.frm', procedures: [] },
              ],
            }],
          };
        }
        throw new Error(`不应调用 ${method}`);
      },
    } as never,
  });
  const tree = await api.language.getProjectTree();
  assert.deepEqual(calls, ['vba/projectTree']);
  const project = tree.projects[0]!;
  assert.equal(project.name, 'Book1');
  assert.equal(project.root, '/work/Book1');
  assert.equal(project.modules.length, 3);
  const module1 = project.modules.find(item => item.name === 'Module1')!;
  assert.equal(module1.kind, 'standard');
  assert.equal(module1.uri, 'file:///work/Book1/Module1.bas');
  assert.equal(module1.relativePath, 'Module1.bas');
  const sheet1 = project.modules.find(item => item.name === 'Sheet1')!;
  assert.equal(sheet1.kind, 'document');
  assert.equal(sheet1.sheetName, 'Data');
  assert.equal(sheet1.relativePath, 'Sheet1.cls');
  const form1 = project.modules.find(item => item.name === 'UserForm1')!;
  assert.equal(form1.kind, 'form');
  assert.equal(form1.relativePath, 'UserForm1.frm');

  const fallbackCalls: string[] = [];
  const fallbackApi = createVbadminxApi({
    provider: {} as never,
    client: {
      async sendRequest(method: string) {
        fallbackCalls.push(method);
        if (method === 'vba/projectTree') { throw new Error('vba/projectTree 不可用'); }
        if (method === 'vba/projectStatus') {
          return { projects: [{ name: 'Legacy', root: '/legacy', errors: ['warn'] }] };
        }
        throw new Error(`不应调用 ${method}`);
      },
    } as never,
  });
  const fallbackTree = await fallbackApi.language.getProjectTree();
  assert.deepEqual(fallbackCalls, ['vba/projectTree', 'vba/projectStatus']);
  assert.equal(fallbackTree.projects[0]!.name, 'Legacy');
  assert.deepEqual(fallbackTree.projects[0]!.modules, []);
  assert.deepEqual(fallbackTree.projects[0]!.errors, ['warn']);
});
