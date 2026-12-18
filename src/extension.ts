import { randomUUID } from 'node:crypto';
import path from 'node:path';
import * as vscode from 'vscode';
import type { LanguageClient } from 'vscode-languageclient/node';
import {
  createVbadminxApi,
  type VbadminxApi,
  type VbeDebugProvider,
  type VbeFormsProvider,
  type VbeSyncEvent,
  type VbeSyncProvider,
  type VbeSyncResult,
} from './api';
import { registerComCommands } from './com';
import { registerComDiscovery } from './comDiscovery';
import { readContext, registerVbaAgentTools, VbaContextTool } from './contextTool';
import { registerVbaDebugging } from './debug/vbaDebugAdapter';
import { registerEncodingChecks } from './encoding';
import { updateControlInFrmText } from './formDesigner';
import { parseFormDesign } from './formDesign';
import { registerFormPreview } from './formPreview';
import { completeChat } from './goClient';
import { activateLocale, localeLabel, t, watchLanguage } from './i18n';
import { startLanguageClient } from './languageClient';
import { startMcpBridge, type McpBridgeHandle } from './mcpBridge';
import { getConnection, GoProvider, KEY_NAME, VENDOR } from './provider';
import { registerSnippetSupport } from './snippets';
import { registerSymbolsView } from './symbolsView';
import { VbeFileSystemProvider, VbeManager } from './vbe/bridge';
import { VbeSyncManager, type VbeSyncSummary } from './vbe/syncManager';
import {
  buildVbeUri,
  pointsToTwips,
  twipsToPoints,
  type VbeBridgeEvent,
  type VbeBridgeTransport,
  type VbeComponentKind,
  type VbeSyncMode,
} from './vbe/types';
import { registerVbeProjectTree, type VbeTreeNode } from './vbeProjectTree';

function createUnsupportedVbeTransport(): VbeBridgeTransport {
  const unsupported = (action: string): never => {
    throw new Error(`VBE 实时桥接仅支持 Windows（${action} 需要 Windows + Excel COM）。`);
  };
  return {
    connect: async () => unsupported('connect'),
    disconnect: async () => undefined,
    listProjects: async () => unsupported('listProjects'),
    getComponentCode: async () => unsupported('getComponentCode'),
    setComponentCode: async () => unsupported('setComponentCode'),
    addComponent: async () => unsupported('addComponent'),
    removeComponent: async () => unsupported('removeComponent'),
    renameComponent: async () => unsupported('renameComponent'),
    runMacro: async () => unsupported('runMacro'),
    evalImmediate: async () => unsupported('evalImmediate'),
    getFormDesigner: async () => unsupported('getFormDesigner'),
    setFormControl: async () => unsupported('setFormControl'),
    addFormControl: async () => unsupported('addFormControl'),
    removeFormControl: async () => unsupported('removeFormControl'),
    captureVbeWindow: async () => unsupported('captureVbeWindow'),
    focusVbeWindow: async () => unsupported('focusVbeWindow'),
    dockVbeWindow: async () => unsupported('dockVbeWindow'),
    pollChanges: async () => ({ changes: [], projects: [] }),
    onEvent: (_listener: (event: VbeBridgeEvent) => void) => ({ dispose: () => undefined }),
    dispose: () => undefined,
  };
}

function readVbeConfig(): { syncMode: VbeSyncMode; pollIntervalMs: number; mcpEnabled: boolean } {
  const cfg = vscode.workspace.getConfiguration('vbadminx');
  const rawSyncMode = cfg.get<string>('vbe.syncMode', 'realtime');
  const syncMode: VbeSyncMode = rawSyncMode === 'onSave' || rawSyncMode === 'manual' ? rawSyncMode : 'realtime';
  const rawPoll = cfg.get<number>('vbe.pollIntervalMs', 1200);
  const pollIntervalMs = typeof rawPoll === 'number' && Number.isFinite(rawPoll)
    ? Math.max(300, Math.min(30_000, Math.round(rawPoll)))
    : 1200;
  const mcpEnabled = cfg.get<boolean>('mcp.enabled', true);
  return { syncMode, pollIntervalMs, mcpEnabled };
}

function workspaceRoots(): string[] {
  return (vscode.workspace.workspaceFolders ?? [])
    .filter(folder => folder.uri.scheme === 'file')
    .map(folder => folder.uri.fsPath);
}

function assertTrustedAction(action: string): void {
  if (!vscode.workspace.isTrusted) {
    throw new Error(`请先信任工作区，再执行${action}。`);
  }
}

function extractTreeTarget(arg: unknown): { project?: string; component?: string; procedure?: string; kind?: VbeComponentKind } {
  if (!arg || typeof arg !== 'object') { return {}; }
  const node = arg as Partial<VbeTreeNode> & { project?: string; component?: string; procedure?: string };
  if (node.kind === 'procedure') {
    return {
      project: node.projectName,
      component: node.componentName,
      procedure: node.label,
      kind: node.componentKind,
    };
  }
  return {
    project: node.projectName ?? (typeof node.project === 'string' ? node.project : undefined),
    component: node.componentName ?? (typeof node.component === 'string' ? node.component : undefined),
    procedure: typeof node.procedure === 'string' ? node.procedure : undefined,
    kind: node.componentKind,
  };
}

function mergeSyncSummaries(first: VbeSyncSummary, second: VbeSyncSummary): VbeSyncSummary {
  const seen = new Set<string>();
  const conflictItems = [...first.conflictItems, ...second.conflictItems].filter(item => {
    const key = `${item.project.toLowerCase()}::${item.component.toLowerCase()}`;
    if (seen.has(key)) { return false; }
    seen.add(key);
    return true;
  });
  return {
    pulled: first.pulled + second.pulled,
    pushed: first.pushed + second.pushed,
    skipped: first.skipped + second.skipped,
    conflicts: conflictItems.length,
    conflictItems,
  };
}

export async function activate(context: vscode.ExtensionContext): Promise<VbadminxApi> {
  // 先确定界面语言，后续所有提示都按当前语言输出。
  activateLocale();
  const provider = new GoProvider(context);
  const output = vscode.window.createOutputChannel('VBAdminx');
  const guarded = <A extends unknown[]>(action: (...args: A) => Promise<unknown>) => async (...args: A) => {
    try { return await action(...args); }
    catch (error) {
      if (error instanceof vscode.CancellationError || (error instanceof Error && error.name === 'AbortError')) { return; }
      const message = error instanceof Error ? error.message : t('error.generic');
      void vscode.window.showErrorMessage(t('error.prefix', message));
    }
  };

  const initialConfig = readVbeConfig();
  const vbeManager = process.platform === 'win32'
    ? new VbeManager(undefined, {
        pollIntervalMs: initialConfig.pollIntervalMs,
        transportOptions: {
          extensionPath: context.extensionPath,
          logger: line => output.appendLine(`[VBE] ${line}`),
        },
      })
    : new VbeManager(createUnsupportedVbeTransport(), { autoPoll: false });

  const vbeFs = new VbeFileSystemProvider(vbeManager);
  const syncManager = new VbeSyncManager(vbeManager, {
    projectRoots: workspaceRoots(),
    mode: initialConfig.syncMode,
    onError: error => {
      const msg = error instanceof Error ? error.message : String(error);
      output.appendLine(`[VBE Sync] ${msg}`);
    },
  });

  const vbeTreeChangeEmitter = new vscode.EventEmitter<void>();
  const syncEventEmitter = new vscode.EventEmitter<VbeSyncEvent>();

  context.subscriptions.push(
    output,
    provider,
    vbeManager,
    vbeFs,
    syncManager,
    vbeTreeChangeEmitter,
    syncEventEmitter,
    vscode.workspace.registerFileSystemProvider('vbe', vbeFs, { isCaseSensitive: false }),
    vscode.lm.registerLanguageModelChatProvider(VENDOR, provider),
    vscode.lm.registerTool('get_vba_context', new VbaContextTool()),
    vscode.workspace.onDidChangeConfiguration(event => {
      if (event.affectsConfiguration('vbadminx.go')) { provider.refresh(); }
      if (event.affectsConfiguration('vbadminx.vbe.syncMode')) {
        syncManager.setMode(readVbeConfig().syncMode);
      }
    }),
    vscode.workspace.onDidChangeWorkspaceFolders(() => {
      syncManager.setProjectRoots(workspaceRoots());
      vbeTreeChangeEmitter.fire();
    }),
    vscode.workspace.onDidChangeTextDocument(event => {
      if (event.document.uri.scheme === 'file' && /\.(?:bas|cls|frm)$/i.test(event.document.uri.fsPath)) {
        syncManager.notifyLocalChange(event.document.uri.toString(), 'change');
      }
    }),
    vscode.workspace.onDidSaveTextDocument(document => {
      if (document.uri.scheme === 'file' && /\.(?:bas|cls|frm)$/i.test(document.uri.fsPath)) {
        syncManager.notifyLocalChange(document.uri.toString(), 'save');
      }
    }),
    vscode.commands.registerCommand('vbadminx.configureGo', guarded(async () => {
      const key = await vscode.window.showInputBox({
        title: t('go.saveKey.title'),
        prompt: t('go.saveKey.prompt'),
        password: true,
        ignoreFocusOut: true,
        validateInput: value => value.trim() ? undefined : t('go.saveKey.required'),
      });
      if (key === undefined) { return; }
      await context.secrets.store(KEY_NAME, key.trim());
      await vscode.workspace.getConfiguration('vbadminx.go').update('connection', 'direct', vscode.ConfigurationTarget.Global);
      provider.refresh();
      void vscode.window.showInformationMessage(t('go.saveKey.saved'));
    })),
    vscode.commands.registerCommand('vbadminx.clearGoKey', guarded(async () => {
      await context.secrets.delete(KEY_NAME);
      provider.refresh();
      void vscode.window.showInformationMessage(t('go.clearKey.done'));
    })),
    vscode.commands.registerCommand('vbadminx.previewContext', guarded(async () => {
      const source = new vscode.CancellationTokenSource();
      try {
        const result = readContext({ mode: 'selection' }, source.token);
        const document = await vscode.workspace.openTextDocument({ language: 'json', content: result });
        await vscode.window.showTextDocument(document, { preview: true, viewColumn: vscode.ViewColumn.Beside });
      } finally { source.dispose(); }
    })),
    vscode.commands.registerCommand('vbadminx.testGo', guarded(async () => {
      if (!vscode.workspace.isTrusted) { throw new Error(t('go.test.untrusted')); }
      const connection = await getConnection(context);
      const answer = await vscode.window.showInformationMessage(
        t('go.test.confirm', new URL(connection.baseUrl).origin, connection.model),
        { modal: true }, t('go.test.button'),
      );
      if (answer !== t('go.test.button')) { return; }
      await vscode.window.withProgress({ location: vscode.ProgressLocation.Notification, title: t('go.test.progress'), cancellable: true }, async (_progress, token) => {
        const abort = new AbortController();
        const subscription = token.onCancellationRequested(() => abort.abort());
        try {
          const result = await completeChat({
            ...connection,
            sessionId: `ses_${randomUUID().replaceAll('-', '')}`,
            messages: [{ role: 'user', content: 'In VBA, what does Option Explicit do? Answer in one short sentence.' }],
            maxTokens: 128,
          }, () => {}, abort.signal);
          output.appendLine(t('go.test.success', connection.model, result.text));
          output.show(true);
        } finally { subscription.dispose(); }
      });
    })),
  );

  context.subscriptions.push(...registerComCommands(context));
  context.subscriptions.push(registerComDiscovery(context));
  registerEncodingChecks(context);
  registerSnippetSupport(context);

  const client: LanguageClient = await startLanguageClient(context);

  // 工程符号查询：转发给语言服务器，供“VBA 符号”视图使用。
  context.subscriptions.push(vscode.commands.registerCommand('vbadminx.workspaceSymbols', async (query: string) => {
    const uri = vscode.window.activeTextEditor?.document.uri;
    if (!uri || !/vba/i.test(vscode.window.activeTextEditor?.document.languageId ?? '')) { return []; }
    if (!vscode.workspace.isTrusted) { return []; }
    return await client.sendRequest('vba/context', { uri: uri.toString(), mode: 'symbols', query: query ?? '' });
  }));
  registerSymbolsView(context);

  // 窗体设计器与 VBE 原生界面嵌入视图（传入实时 VBE 桥接）。
  registerFormPreview(context, {
    transport: vbeManager.transport,
    isConnected: () => vbeManager.connected,
    connect: opts => vbeManager.connect(opts),
    onEvent: (listener: (event: { type: string; [key: string]: unknown }) => void) =>
      vbeManager.transport.onEvent(event => listener(event as { type: string; [key: string]: unknown })),
  });

  // 原生 VS Code 调试器（F5 运行/调试 + 断点 + 调用栈 + 变量 + Debug Console 立即窗口）。
  registerVbaDebugging(context, { getTransport: () => (vbeManager.connected ? vbeManager.transport : undefined) });

  // 侧栏 VBA 工程树（连接 VBE 时展示实时 VBAProject 树；离线时展示工程树）。
  const projectTree = registerVbeProjectTree(context, {
    getVbeState: () => ({
      connected: vbeManager.connected,
      projects: vbeManager.projects,
      hostApp: vbeManager.hostApp,
    }),
    getSyncMappings: () => syncManager.getMappings(),
    onDidChange: vbeTreeChangeEmitter.event,
    openVbeUri: async (uri, line) => {
      const document = await vscode.workspace.openTextDocument(uri);
      const options: vscode.TextDocumentShowOptions = { preview: true, preserveFocus: false };
      if (line !== undefined && line >= 0) {
        const position = new vscode.Position(Math.max(0, Math.floor(line)), 0);
        options.selection = new vscode.Range(position, position);
      }
      await vscode.window.showTextDocument(document, options);
    },
  });

  const status = vscode.window.createStatusBarItem(vscode.StatusBarAlignment.Right, 100);
  const updateStatusBar = (): void => {
    if (vbeManager.connected) {
      status.text = `$(plug) VBAdminx · VBE (${vbeManager.projects.length})`;
      status.tooltip = `VBE 已连接（${vbeManager.hostApp ?? 'Excel'} ${vbeManager.hostVersion ?? ''}）。点击查看工程索引。`;
    } else if (vbeManager.status === 'connecting') {
      status.text = '$(sync~spin) VBAdminx · 连接 VBE…';
      status.tooltip = '正在连接 VBE 编辑器…';
    } else {
      status.text = '$(symbol-method) VBAdminx';
      status.tooltip = t('status.tooltip');
    }
  };
  updateStatusBar();
  status.command = 'vbadminx.projectStatus';
  status.show();
  context.subscriptions.push(status);

  context.subscriptions.push(
    vbeManager.onDidChangeState(() => {
      updateStatusBar();
      vbeTreeChangeEmitter.fire();
    }),
    vbeManager.onDidChangeProjects(() => {
      updateStatusBar();
      vbeTreeChangeEmitter.fire();
    }),
    vbeManager.onDidReceiveChanges(() => {
      vbeTreeChangeEmitter.fire();
    }),
  );

  const executeBidirectionalSync = async (
    mode: 'syncNow' | 'pullAll' | 'pushAll',
    project?: string,
    component?: string,
  ): Promise<VbeSyncResult> => {
    if (!vbeManager.connected) {
      throw new Error('尚未连接 VBE 编辑器，请先执行“VBAdminx: 连接 VBE 编辑器”。');
    }
    let summary: VbeSyncSummary;
    if (mode === 'pullAll') {
      summary = await syncManager.pullAll(project);
    } else if (mode === 'pushAll') {
      summary = await syncManager.pushAll(project);
    } else if (project && component) {
      const mapping = syncManager.getMapping(project, component);
      if (mapping?.localUri) {
        const res = await syncManager.syncFile(mapping.localUri);
        summary = {
          pulled: res.action === 'pulled' ? 1 : 0,
          pushed: res.action === 'pushed' ? 1 : 0,
          skipped: res.action === 'inSync' || res.action === 'skipped' ? 1 : 0,
          conflicts: res.action === 'conflict' && res.conflict ? 1 : 0,
          conflictItems: res.conflict ? [res.conflict] : [],
        };
      } else {
        const pushed = await syncManager.pushAll(project);
        const pulled = await syncManager.pullAll(project);
        summary = mergeSyncSummaries(pushed, pulled);
      }
    } else {
      const pushed = await syncManager.pushAll(project);
      const pulled = await syncManager.pullAll(project);
      summary = mergeSyncSummaries(pushed, pulled);
    }

    const at = Date.now();
    const result: VbeSyncResult = {
      ok: summary.conflicts === 0,
      action: mode,
      project,
      component,
      pulled: summary.pulled,
      pushed: summary.pushed,
      skipped: summary.skipped,
      conflicts: summary.conflictItems,
      at,
    };
    vbeTreeChangeEmitter.fire();
    syncEventEmitter.fire({ type: mode, result, project, component, at });
    return result;
  };

  // VBE 连接 / 双向同步 / 组件管理命令。
  const runSync = async (mode: 'syncNow' | 'pullAll' | 'pushAll', project?: string): Promise<void> => {
    assertTrustedAction('同步 VBE');
    const result = await executeBidirectionalSync(mode, project);
    const conflictItems = result.conflicts ?? [];
    if (conflictItems.length) {
      const choice = await vscode.window.showWarningMessage(
        `VBE 同步完成（推送 ${result.pushed ?? 0}，拉取 ${result.pulled ?? 0}），发现 ${conflictItems.length} 个双向冲突。`,
        '解决冲突',
        '稍后处理',
      );
      if (choice === '解决冲突') {
        for (const conflict of conflictItems) {
          const picked = await vscode.window.showQuickPick(
            [
              { label: '保留工作区本地版本（推送到 VBE）', winner: 'local' as const },
              { label: '采用 VBE 中的版本（覆盖工作区）', winner: 'vbe' as const },
            ],
            { title: `同步冲突：${conflict.project}/${conflict.component}`, ignoreFocusOut: true },
          );
          if (picked) {
            await syncManager.resolveConflict(conflict.project, conflict.component, picked.winner);
          }
        }
        vbeTreeChangeEmitter.fire();
      }
    } else {
      void vscode.window.showInformationMessage(
        `VBE 同步完成：本地→VBE ${result.pushed ?? 0} 项，VBE→本地 ${result.pulled ?? 0} 项。`,
      );
    }
  };

  const pickProjectName = async (preferred?: string): Promise<string | undefined> => {
    if (preferred) { return preferred; }
    if (!vbeManager.projects.length) { return undefined; }
    if (vbeManager.projects.length === 1) { return vbeManager.projects[0]!.name; }
    const picked = await vscode.window.showQuickPick(
      vbeManager.projects.map(project => ({ label: project.name, description: project.fileName })),
      { title: '选择 VBE 工程', ignoreFocusOut: true },
    );
    return picked?.label;
  };

  context.subscriptions.push(
    vscode.commands.registerCommand('vbadminx.vbeConnect', guarded(async () => {
      assertTrustedAction('连接 VBE');
      const connectActive = async (workbookPath?: string, launchIfMissing = false) => {
        const result = await vbeManager.connect({ workbookPath, launchIfMissing });
        void projectTree.refresh();
        if (result.projects.length && workspaceRoots().length) {
          await executeBidirectionalSync('syncNow').catch((err: unknown) => output.appendLine(`[VBE Sync] ${String(err)}`));
        }
        void vscode.window.showInformationMessage(
          `已连接 ${result.hostApp} ${result.hostVersion}，发现 ${result.projects.length} 个 VBA 工程。`,
        );
      };
      try {
        await connectActive(undefined, false);
      } catch (error) {
        const msg = error instanceof Error ? error.message : String(error);
        const choice = await vscode.window.showWarningMessage(
          `未能直接附着正在运行的 Excel VBE：${msg}`,
          '打开工作簿并启动 Excel',
          '取消',
        );
        if (choice !== '打开工作簿并启动 Excel') { return; }
        const files = await vscode.window.showOpenDialog({
          canSelectMany: false,
          filters: { 'Excel Macro Workbook': ['xlsm', 'xlsb', 'xlam', 'xls'] },
          title: '选择要连接的 Excel 工作簿',
        });
        if (!files?.length) { return; }
        await connectActive(files[0]!.fsPath, true);
      }
    })),
    vscode.commands.registerCommand('vbadminx.vbeDisconnect', guarded(async () => {
      await vbeManager.disconnect();
      void projectTree.refresh();
      void vscode.window.showInformationMessage('已断开与 VBE 编辑器的连接。');
    })),
    vscode.commands.registerCommand('vbadminx.vbeSyncNow', guarded(async () => {
      await runSync('syncNow');
    })),
    vscode.commands.registerCommand('vbadminx.vbeSyncPull', guarded(async () => {
      await runSync('pullAll');
    })),
    vscode.commands.registerCommand('vbadminx.vbeSyncPush', guarded(async () => {
      await runSync('pushAll');
    })),
    vscode.commands.registerCommand('vbadminx.vbeAddModule', guarded(async (treeArg?: unknown) => {
      assertTrustedAction('新建 VBE 组件');
      if (!vbeManager.connected) { throw new Error('请先连接 VBE 编辑器。'); }
      const target = extractTreeTarget(treeArg);
      const project = await pickProjectName(target.project);
      if (!project) { throw new Error('当前没有可用的 VBE 工程。'); }
      const pickedKind = await vscode.window.showQuickPick<vscode.QuickPickItem & { componentKind: VbeComponentKind }>(
        [
          { label: '标准模块 (.bas)', componentKind: 'standard' },
          { label: '类模块 (.cls)', componentKind: 'class' },
          { label: '用户窗体 (.frm)', componentKind: 'form' },
        ],
        { title: '新建 VBE 组件类型', ignoreFocusOut: true },
      );
      if (!pickedKind) { return; }
      const defaultName = pickedKind.componentKind === 'standard' ? 'Module1' : pickedKind.componentKind === 'class' ? 'Class1' : 'UserForm1';
      const name = await vscode.window.showInputBox({
        title: '输入新组件名称',
        placeHolder: defaultName,
        validateInput: value => /^[\p{L}_][\p{L}\p{N}_]*$/u.test(value.trim()) ? undefined : '请输入合法的 VBA 标识符。',
        ignoreFocusOut: true,
      });
      if (!name) { return; }
      const created = await vbeManager.addComponent(project, pickedKind.componentKind, name.trim());
      vbeTreeChangeEmitter.fire();
      const uri = vscode.Uri.parse(buildVbeUri(project, created.name, created.kind));
      const doc = await vscode.workspace.openTextDocument(uri);
      await vscode.window.showTextDocument(doc);
    })),
    vscode.commands.registerCommand('vbadminx.vbeRenameComponent', guarded(async (treeArg?: unknown) => {
      assertTrustedAction('重命名 VBE 组件');
      if (!vbeManager.connected) { throw new Error('请先连接 VBE 编辑器。'); }
      const target = extractTreeTarget(treeArg);
      if (!target.project || !target.component) { throw new Error('请从 VBA 工程树中选择要重命名的组件。'); }
      const newName = await vscode.window.showInputBox({
        title: `重命名 ${target.component}`,
        value: target.component,
        validateInput: value => /^[\p{L}_][\p{L}\p{N}_]*$/u.test(value.trim()) ? undefined : '请输入合法的 VBA 标识符。',
        ignoreFocusOut: true,
      });
      if (!newName || newName.trim() === target.component) { return; }
      await vbeManager.renameComponent(target.project, target.component, newName.trim());
      vbeTreeChangeEmitter.fire();
    })),
    vscode.commands.registerCommand('vbadminx.vbeDeleteComponent', guarded(async (treeArg?: unknown) => {
      assertTrustedAction('删除 VBE 组件');
      if (!vbeManager.connected) { throw new Error('请先连接 VBE 编辑器。'); }
      const target = extractTreeTarget(treeArg);
      if (!target.project || !target.component) { throw new Error('请从 VBA 工程树中选择要删除的组件。'); }
      const confirm = await vscode.window.showWarningMessage(
        `确定从 VBE 工程 ${target.project} 中删除组件 ${target.component}？该操作不可撤销。`,
        { modal: true },
        '删除',
      );
      if (confirm !== '删除') { return; }
      await vbeManager.removeComponent(target.project, target.component);
      vbeTreeChangeEmitter.fire();
    })),
    vscode.commands.registerCommand('vbadminx.vbeRunComponentMacro', guarded(async (treeArg?: unknown) => {
      const target = extractTreeTarget(treeArg);
      if (!target.component) {
        await vscode.commands.executeCommand('vbadminx.runMacro');
        return;
      }
      const procedure = target.procedure ?? await vscode.window.showInputBox({
        title: `运行 ${target.component} 中的宏`,
        placeHolder: '输入 Sub 或 Function 名称',
        ignoreFocusOut: true,
      });
      if (!procedure) { return; }
      const program = target.project && target.kind
        ? buildVbeUri(target.project, target.component, target.kind)
        : undefined;
      await vscode.debug.startDebugging(vscode.workspace.workspaceFolders?.[0], {
        type: 'vba',
        request: 'launch',
        name: `Run ${target.component}.${procedure}`,
        project: target.project,
        component: target.component,
        procedure,
        program,
        noDebug: true,
      });
    })),
    vscode.commands.registerCommand('vbadminx.vbeFocusNativeWindow', guarded(async (treeArg?: unknown) => {
      if (!vbeManager.connected) { throw new Error('尚未连接 VBE 编辑器。'); }
      const target = extractTreeTarget(treeArg);
      if (target.project && target.component && target.kind === 'form') {
        await vbeManager.focusVbeWindow('designer', target.project, target.component);
      } else if (target.project && target.component) {
        await vbeManager.focusVbeWindow('code', target.project, target.component);
      } else {
        await vbeManager.focusVbeWindow('main');
      }
    })),
  );

  // 对外 Provider 适配器（供 Api 和 MCP 服务统一调用）。
  const syncApiProvider: VbeSyncProvider = {
    getMappings: () => syncManager.getMappings(),
    getConflicts: () => syncManager.getConflicts(),
    syncNow: (project, component) => executeBidirectionalSync('syncNow', project, component),
    pullAll: project => executeBidirectionalSync('pullAll', project),
    pushAll: project => executeBidirectionalSync('pushAll', project),
    onDidSync: listener => syncEventEmitter.event(listener),
  };

  const debugApiProvider: VbeDebugProvider = {
    startDebugging: async options => {
      const folder = vscode.workspace.workspaceFolders?.[0];
      const started = await vscode.debug.startDebugging(folder, {
        type: 'vba',
        request: 'launch',
        name: options.procedure ? `VBA: ${options.procedure}` : 'VBAdminx VBA',
        procedure: options.procedure,
        project: options.project,
        component: options.component,
        args: options.args,
        breakpoints: options.breakpoints,
      });
      return {
        started,
        state: {
          active: started,
          mode: started ? 'run' : 'design',
          project: options.project,
          component: options.component,
          procedure: options.procedure,
        },
      };
    },
    stopDebugging: async () => {
      if (vscode.debug.activeDebugSession?.type === 'vba') {
        await vscode.debug.stopDebugging(vscode.debug.activeDebugSession);
      }
    },
    evaluateImmediate: async (expression, project) => {
      if (vbeManager.connected) {
        const targetProject = project ?? vbeManager.projects[0]?.name;
        if (!targetProject) { throw new Error('没有可用的 VBE 工程。'); }
        return await vbeManager.evalImmediate(targetProject, expression);
      }
      if (vscode.debug.activeDebugSession?.type === 'vba') {
        const response = await vscode.debug.activeDebugSession.customRequest('evaluate', {
          expression,
          context: 'repl',
        }) as { result?: string; type?: string } | undefined;
        return { ok: true, output: response?.result ?? '', valueType: response?.type };
      }
      throw new Error('VBE 未连接且当前没有活动的 VBA 调试会话。');
    },
  };

  const formsApiProvider: VbeFormsProvider = {
    getFormDesign: async (project, component) => {
      if (vbeManager.connected) {
        return await vbeManager.getFormDesigner(project, component);
      }
      const matches = await vscode.workspace.findFiles(`**/${component.replace(/\.frm$/i, '')}.frm`, '**/node_modules/**', 1);
      if (!matches.length) { throw new Error(`找不到窗体 ${component}.frm。`); }
      const doc = await vscode.workspace.openTextDocument(matches[0]!);
      const parsed = parseFormDesign(doc.getText());
      return {
        project,
        component,
        caption: parsed.root?.properties.Caption ?? component,
        widthPt: twipsToPoints(Number(parsed.root?.properties.ClientWidth ?? 4800)),
        heightPt: twipsToPoints(Number(parsed.root?.properties.ClientHeight ?? 3600)),
        designerHash: 'offline',
        controls: (parsed.root?.children ?? []).map(child => ({
          name: child.name,
          type: child.type,
          leftPt: twipsToPoints(Number(child.properties.Left ?? 0)),
          topPt: twipsToPoints(Number(child.properties.Top ?? 0)),
          widthPt: twipsToPoints(Number(child.properties.Width ?? 1200)),
          heightPt: twipsToPoints(Number(child.properties.Height ?? 360)),
          caption: child.properties.Caption,
          text: child.properties.Text,
          visible: child.properties.Visible !== 'False' && child.properties.Visible !== '0',
          enabled: child.properties.Enabled !== 'False' && child.properties.Enabled !== '0',
          tabIndex: Number(child.properties.TabIndex ?? 0),
        })),
      };
    },
    openFormDesigner: async (project, component) => {
      await vscode.commands.executeCommand('vbadminx.openFormDesigner', project, component);
    },
    updateFormControl: async (project, component, controlName, properties) => {
      if (vbeManager.connected) {
        return await vbeManager.setFormControl(project, component, controlName, properties);
      }
      const matches = await vscode.workspace.findFiles(`**/${component.replace(/\.frm$/i, '')}.frm`, '**/node_modules/**', 1);
      if (!matches.length) { throw new Error(`找不到窗体 ${component}.frm。`); }
      const doc = await vscode.workspace.openTextDocument(matches[0]!);
      const twipsPatch: Record<string, string | number | boolean> = {};
      for (const [key, value] of Object.entries(properties)) {
        if ((key === 'Left' || key === 'Top' || key === 'Width' || key === 'Height') && typeof value === 'number') {
          twipsPatch[key] = pointsToTwips(value);
        } else if (typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean') {
          twipsPatch[key] = value;
        }
      }
      const updated = updateControlInFrmText(doc.getText(), controlName, twipsPatch);
      const edit = new vscode.WorkspaceEdit();
      edit.replace(doc.uri, new vscode.Range(doc.positionAt(0), doc.positionAt(doc.getText().length)), updated);
      await vscode.workspace.applyEdit(edit);
      return await formsApiProvider.getFormDesign!(project, component);
    },
  };

  let mcpHandle: McpBridgeHandle | undefined;
  const api = createVbadminxApi({
    provider,
    client,
    vbe: vbeManager.transport,
    sync: syncApiProvider,
    debug: debugApiProvider,
    forms: formsApiProvider,
    getMcpServerInfo: () => mcpHandle?.getServerInfo() ?? {
      name: 'vbadminx-mcp',
      version: '1.0.0',
      enabled: initialConfig.mcpEnabled,
      running: false,
      tools: [],
      resources: [],
    },
  });

  if (initialConfig.mcpEnabled) {
    try {
      mcpHandle = await startMcpBridge({
        deps: {
          api,
          client,
          vbe: vbeManager.transport,
        },
        registerProvider: true,
      });
      output.appendLine(`[MCP] Ready at ${mcpHandle.url}`);
    } catch (error) {
      output.appendLine(`[MCP] Failed to start bridge: ${error instanceof Error ? error.message : String(error)}`);
    }
  }

  context.subscriptions.push(
    { dispose: () => { void mcpHandle?.dispose(); } },
    vscode.commands.registerCommand('vbadminx.showMcpInfo', guarded(async () => {
      const info = await api.mcp.getServerInfo();
      const stdioBundle = context.asAbsolutePath(path.join('dist', 'mcp-server.bundle.js'));
      const payload = {
        ...info,
        stdioServerCommand: 'node',
        stdioServerArgs: [stdioBundle, '--workspace', workspaceRoots()[0] ?? ''],
        bridgeEnv: mcpHandle ? { VBADMINX_BRIDGE_URL: mcpHandle.url, VBADMINX_BRIDGE_TOKEN: '<session-token-hidden>' } : undefined,
        vscodeNativeProviderId: 'vbadminx-mcp',
      };
      const doc = await vscode.workspace.openTextDocument({ language: 'json', content: JSON.stringify(payload, null, 2) });
      await vscode.window.showTextDocument(doc, { preview: true });
    })),
  );

  // 注册原生 VS Code AI Agent 工具（vba_project_tree / vba_module_rw / vba_vbe_exec / vba_vbe_sync / vba_form_design）。
  registerVbaAgentTools(context, { api, client });

  // 语言设置变化：刷新符号视图分组名与状态栏提示。
  watchLanguage(context, () => {
    updateStatusBar();
    void vscode.commands.executeCommand('vbadminx.refreshSymbols');
    void projectTree.refresh();
    output.appendLine(t('language.changed', localeLabel()));
  });

  return api;
}
