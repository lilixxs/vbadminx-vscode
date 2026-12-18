import { test } from 'node:test';
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { promises as fs } from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
import { createMessageConnection, StreamMessageReader, StreamMessageWriter } from 'vscode-jsonrpc/node';
import {
  adjustLocalLineForVbeBody,
  buildVbeTreeModel,
  formatVbeComponentLabel,
  type VbeTreeNode,
  type VbeTreeProjectData,
} from '../src/vbeProjectTree.js';
import type { VbeProjectInfo, VbeSyncMapping } from '../src/vbe/types.js';

function category(node: VbeTreeNode, key: string): VbeTreeNode | undefined {
  return node.children.find(child => child.category === key);
}

function componentNamed(project: VbeTreeNode, name: string): VbeTreeNode | undefined {
  for (const group of project.children) {
    const found = group.children.find(child => child.kind === 'component' && child.componentName === name);
    if (found) { return found; }
  }
  return undefined;
}

function referenceNamed(project: VbeTreeNode, name: string): VbeTreeNode | undefined {
  return category(project, 'references')?.children.find(child => child.label === name);
}

const liveProject: VbeProjectInfo = {
  name: 'Book1',
  fileName: 'Book1.xlsm',
  protection: 0,
  components: [
    {
      name: 'ThisWorkbook', kind: 'document', vbeType: 100, lineCount: 10,
      procedures: [{ name: 'Workbook_Open', kind: 'sub', startLine: 3, lineCount: 3 }],
    },
    {
      name: 'Sheet1', kind: 'document', vbeType: 100, lineCount: 20, sheetName: 'DataSheet',
      procedures: [{ name: 'Worksheet_Change', kind: 'sub', startLine: 2, lineCount: 4 }],
    },
    { name: 'Sheet2', kind: 'document', vbeType: 100, lineCount: 5, sheetName: 'Sheet2' },
    {
      name: 'UserForm1', kind: 'form', vbeType: 3, lineCount: 8,
      procedures: [{ name: 'UserForm_Click', kind: 'sub', startLine: 1, lineCount: 2 }],
    },
    {
      name: 'Module1', kind: 'standard', vbeType: 1, lineCount: 30, codeHash: 'hash-1',
      procedures: [
        { name: 'Main', kind: 'sub', startLine: 5, lineCount: 4 },
        { name: 'Calc', kind: 'function', startLine: 12, lineCount: 6 },
        { name: 'Value', kind: 'property', startLine: 20, lineCount: 3 },
      ],
    },
    {
      name: 'Class1', kind: 'class', vbeType: 2, lineCount: 15, codeHash: 'hash-2',
      procedures: [{ name: 'Init', kind: 'sub', startLine: 2, lineCount: 2 }],
    },
  ],
  references: [
    {
      name: 'VBA', description: 'Visual Basic For Applications', guid: '{000204EF-0000-0000-C000-000000000046}',
      major: 4, minor: 2, fullPath: 'C:\\Program Files\\Common\\VBA7.1\\VBE7.DLL', isBroken: false, builtIn: true,
    },
    {
      name: 'MissingLib', description: 'Missing Library', guid: '{11111111-2222-3333-4444-555555555555}',
      major: 1, minor: 0, fullPath: 'C:\\Libs\\missing.dll', isBroken: true, builtIn: false,
    },
  ],
};

const offlineProject: VbeTreeProjectData = {
  name: 'Workbook',
  root: '/workspace/workbook',
  host: 'Excel',
  targetBits: 64,
  components: [
    { name: 'ThisWorkbook', kind: 'document', uri: 'file:///workspace/workbook/ThisWorkbook.cls', procedures: [] },
    {
      name: 'Sheet1', kind: 'document', uri: 'file:///workspace/workbook/Sheet1.cls', sheetName: 'Orders',
      procedures: [{ name: 'Worksheet_Activate', kind: 'sub', line: 12, endLine: 14 }],
    },
    {
      name: 'Module1', kind: 'standard', uri: 'file:///workspace/workbook/Module1.bas',
      procedures: [
        { name: 'Zeta', kind: 'sub', line: 20, endLine: 25 },
        { name: 'Alpha', kind: 'sub', line: 2, endLine: 5 },
        { name: 'Getter', kind: 'property', line: 30, endLine: 33 },
        { name: 'MyType', kind: 'type', line: 35, endLine: 38 },
        { name: 'Color', kind: 'enum', line: 40, endLine: 44 },
        { name: 'MAX', kind: 'constant', line: 46, endLine: 46 },
      ],
    },
    { name: 'Helper', kind: 'class', uri: 'file:///workspace/workbook/Helper.cls', procedures: [] },
    { name: 'Dlg', kind: 'form', uri: 'file:///workspace/workbook/Dlg.frm', procedures: [] },
  ],
  references: [
    { name: 'Excel', guid: '{00020813-0000-0000-C000-000000000046}', major: 1, minor: 9, bitness: 64, source: 'reference' },
    { name: 'Excel', guid: '{00020813-0000-0000-C000-000000000046}', major: 1, minor: 9, bitness: 64, source: 'typeIndex' },
    { name: 'Missing', guid: '{AAAAAAAA-0000-0000-0000-000000000000}', major: 2, minor: 0, bitness: 64, source: 'reference' },
    { name: 'ADODB', guid: '{B691E011-1797-432E-907A-4D8C69339129}', major: 2, minor: 8, bitness: 32, source: 'typeIndex' },
  ],
};

// ---------------------------------------------------------------------------
// 已连接 VBE：工程、分类顺序、Sheet 显示、过程与引用
// ---------------------------------------------------------------------------

test('已连接 VBE：按 VBE 顺序生成分类并格式化 Sheet CodeName (SheetName)', () => {
  const roots = buildVbeTreeModel({ connected: true, vbeProjects: [liveProject], hostApp: 'Excel' });
  assert.equal(roots.length, 1);
  const project = roots[0]!;
  assert.equal(project.label, 'VBAProject (Book1)');
  assert.equal(project.description, '已连接 VBE · Book1.xlsm');
  assert.equal(project.contextValue, 'vbeProject');
  assert.equal(project.connected, true);
  assert.match(project.tooltip ?? '', /已连接 VBE/);
  assert.match(project.tooltip ?? '', /宿主: Excel/);

  assert.deepEqual(project.children.map(child => child.category), ['documents', 'forms', 'modules', 'classes', 'references']);
  assert.deepEqual(project.children.map(child => child.label), ['Microsoft Excel Objects', 'Forms', 'Modules', 'Class Modules', 'References']);
  for (const child of project.children) {
    assert.equal(child.kind, 'category');
    assert.equal(child.contextValue, 'vbeCategory');
  }

  const documents = category(project, 'documents')!;
  assert.deepEqual(documents.children.map(child => child.label), ['Sheet1 (DataSheet)', 'Sheet2', 'ThisWorkbook']);
  assert.equal(documents.children.every(child => child.contextValue === 'vbeComponent:document'), true);
  const sheet1 = componentNamed(project, 'Sheet1')!;
  assert.equal(sheet1.sheetName, 'DataSheet');
  assert.equal(sheet1.componentKind, 'document');
  assert.equal(sheet1.uri, 'vbe:/Book1/Sheet1.cls');
  const sheet2 = componentNamed(project, 'Sheet2')!;
  assert.equal(sheet2.label, 'Sheet2');
  // 表名与代码名相同时不追加括号。
  assert.equal(formatVbeComponentLabel('Sheet2', 'Sheet2'), 'Sheet2');
  assert.equal(formatVbeComponentLabel('Sheet1', ' DataSheet '), 'Sheet1 (DataSheet)');

  assert.deepEqual(category(project, 'forms')!.children.map(child => child.label), ['UserForm1']);
  assert.equal(componentNamed(project, 'UserForm1')!.contextValue, 'vbeComponent:form');
  assert.deepEqual(category(project, 'modules')!.children.map(child => child.label), ['Module1']);
  assert.equal(componentNamed(project, 'Module1')!.contextValue, 'vbeComponent:standard');
  assert.deepEqual(category(project, 'classes')!.children.map(child => child.label), ['Class1']);
  assert.equal(componentNamed(project, 'Class1')!.contextValue, 'vbeComponent:class');
});

test('已连接 VBE：组件展开过程列表（Sub/Function/Property）并回退到 vbe:// 或本地文件', () => {
  const roots = buildVbeTreeModel({ connected: true, vbeProjects: [liveProject] });
  const project = roots[0]!;
  const module1 = componentNamed(project, 'Module1')!;
  assert.equal(module1.description, '仅 VBE');
  assert.equal(module1.uri, 'vbe:/Book1/Module1.bas');
  assert.equal(module1.synced, false);
  assert.equal(module1.vbeUri, 'vbe:/Book1/Module1.bas');
  assert.deepEqual(module1.children.map(child => child.label), ['Main', 'Calc', 'Value']);
  assert.deepEqual(module1.children.map(child => child.description), ['Sub', 'Function', 'Property']);
  assert.deepEqual(module1.children.map(child => child.icon), ['symbol-method', 'symbol-method', 'symbol-property']);
  for (const child of module1.children) {
    assert.equal(child.kind, 'procedure');
    assert.equal(child.contextValue, 'vbeProcedure');
    assert.equal(child.uri, 'vbe:/Book1/Module1.bas');
  }
  const main = module1.children[0]!;
  assert.equal(main.line, 4); // VBE 1-based ProcStartLine → 0-based line
  assert.equal(main.endLine, 7);
  assert.equal(main.procedureKind, 'sub');
  assert.equal(main.isVbeBodyLine, true, '在线 VBE 过程行号属于 CodeModule 正文，打开本地文件时需加头偏移');
  const calc = module1.children[1]!;
  assert.equal(calc.line, 11);
  assert.equal(calc.endLine, 16);

  const form = componentNamed(project, 'UserForm1')!;
  assert.equal(form.uri, 'vbe:/Book1/UserForm1.frm');
  assert.equal(form.children[0]!.label, 'UserForm_Click');
  const book = componentNamed(project, 'ThisWorkbook')!;
  assert.equal(book.uri, 'vbe:/Book1/ThisWorkbook.cls');
});

test('已连接 VBE：同步映射显示 已同步 / 待同步 并提供本地文件与 vbe:// 信息', () => {
  const mappings: VbeSyncMapping[] = [
    {
      project: 'Book1', component: 'Module1', kind: 'standard', localUri: 'file:///workspace/Module1.bas',
      vbeUri: 'vbe:/Book1/Module1.bas', lastSyncedHash: 'hash-1', lastDirection: 'vbeToLocal', syncedAt: 100,
    },
    {
      project: 'Book1', component: 'Class1', kind: 'class', localUri: 'file:///workspace/Class1.cls',
      vbeUri: 'vbe:/Book1/Class1.cls', lastSyncedHash: 'old-hash', lastDirection: 'vbeToLocal', syncedAt: 90,
    },
  ];
  const roots = buildVbeTreeModel({ connected: true, vbeProjects: [liveProject], syncMappings: mappings });
  const project = roots[0]!;
  const module1 = componentNamed(project, 'Module1')!;
  assert.equal(module1.synced, true);
  assert.equal(module1.description, '已同步');
  assert.equal(module1.uri, 'file:///workspace/Module1.bas');
  assert.equal(module1.localUri, 'file:///workspace/Module1.bas');
  assert.equal(module1.vbeUri, 'vbe:/Book1/Module1.bas');
  assert.match(module1.tooltip ?? '', /VBE: vbe:\/\/?Book1\/Module1\.bas/);
  assert.match(module1.tooltip ?? '', /本地: file:\/\/\/workspace\/Module1\.bas/);
  assert.equal(module1.children[0]!.uri, 'file:///workspace/Module1.bas');

  const class1 = componentNamed(project, 'Class1')!;
  assert.equal(class1.synced, false);
  assert.equal(class1.description, '待同步');
  assert.equal(class1.uri, 'file:///workspace/Class1.cls');
  assert.equal(class1.children[0]!.uri, 'file:///workspace/Class1.cls');

  const form = componentNamed(project, 'UserForm1')!;
  assert.equal(form.synced, false);
  assert.equal(form.description, '仅 VBE');
});

test('已连接 VBE：引用节点包含 GUID、版本、路径与损坏状态', () => {
  const roots = buildVbeTreeModel({ connected: true, vbeProjects: [liveProject] });
  const project = roots[0]!;
  const references = category(project, 'references')!;
  assert.deepEqual(references.children.map(child => child.label), ['MissingLib', 'VBA']);
  for (const child of references.children) {
    assert.equal(child.contextValue, 'vbeReference');
    assert.equal(child.kind, 'reference');
  }

  const missing = referenceNamed(project, 'MissingLib')!;
  assert.equal(missing.description, '损坏');
  assert.equal(missing.icon, 'warning');
  assert.equal(missing.reference?.broken, true);
  assert.equal(missing.reference?.source, 'vbe');
  const missingDetails = missing.children.map(child => child.label);
  assert.ok(missingDetails.some(line => line.startsWith('GUID: {11111111-2222-3333-4444-555555555555}')));
  assert.ok(missingDetails.includes('版本: 1.0'));
  assert.ok(missingDetails.includes('路径: C:\\Libs\\missing.dll'));
  assert.ok(missingDetails.includes('状态: 损坏 / 缺失'));

  const vba = referenceNamed(project, 'VBA')!;
  assert.equal(vba.description, '4.2');
  assert.equal(vba.icon, 'book');
  assert.equal(vba.reference?.broken, false);
  assert.equal(vba.reference?.builtIn, true);
  assert.ok(vba.children.some(child => child.label === '路径: C:\\Program Files\\Common\\VBA7.1\\VBE7.DLL'));
  assert.ok(vba.children.some(child => child.label === '状态: 内建'));
});

// ---------------------------------------------------------------------------
// 离线工程：LSP vba/projectTree 数据、引用合并与缺失状态
// ---------------------------------------------------------------------------

test('离线工程：按分类展示组件与成员，跳转使用本地文件行号', () => {
  const roots = buildVbeTreeModel({ connected: false, offlineProjects: [offlineProject] });
  assert.equal(roots.length, 1);
  const project = roots[0]!;
  assert.equal(project.label, 'VBAProject (Workbook)');
  assert.equal(project.description, '离线工程 · /workspace/workbook');
  assert.equal(project.connected, false);
  assert.equal(project.contextValue, 'vbeProject');
  assert.match(project.tooltip ?? '', /宿主: Excel/);
  assert.match(project.tooltip ?? '', /目标位数: 64-bit/);

  assert.deepEqual(project.children.map(child => child.category), ['documents', 'forms', 'modules', 'classes', 'references']);
  const documents = category(project, 'documents')!;
  assert.deepEqual(documents.children.map(child => child.label), ['Sheet1 (Orders)', 'ThisWorkbook']);
  assert.equal(documents.children[0]!.contextValue, 'vbeComponent:document');

  const module1 = componentNamed(project, 'Module1')!;
  assert.equal(module1.contextValue, 'vbeComponent:standard');
  assert.equal(module1.uri, 'file:///workspace/workbook/Module1.bas');
  assert.equal(module1.vbeUri, 'vbe:/Workbook/Module1.bas');
  assert.equal(module1.synced, false);
  assert.equal(module1.description, undefined);
  assert.match(module1.tooltip ?? '', /本地: file:\/\/\/workspace\/workbook\/Module1\.bas/);
  assert.deepEqual(module1.children.map(child => child.label), ['Alpha', 'Zeta', 'Getter', 'MyType', 'Color', 'MAX']);
  assert.deepEqual(module1.children.map(child => child.description), ['Sub', 'Sub', 'Property', 'Type', 'Enum', 'Const']);
  assert.deepEqual(module1.children.map(child => child.icon), [
    'symbol-method', 'symbol-method', 'symbol-property', 'symbol-struct', 'symbol-enum', 'symbol-constant',
  ]);
  const alpha = module1.children[0]!;
  assert.equal(alpha.contextValue, 'vbeProcedure');
  assert.equal(alpha.kind, 'procedure');
  assert.equal(alpha.uri, 'file:///workspace/workbook/Module1.bas');
  assert.equal(alpha.line, 2);
  assert.equal(alpha.endLine, 5);
  assert.equal(alpha.procedureKind, 'sub');
  assert.equal(alpha.isVbeBodyLine, undefined, '离线树过程行号已经是本地文件行号');

  assert.equal(componentNamed(project, 'Helper')!.contextValue, 'vbeComponent:class');
  assert.equal(componentNamed(project, 'Dlg')!.contextValue, 'vbeComponent:form');
  assert.equal(category(project, 'classes')!.children[0]!.uri, 'file:///workspace/workbook/Helper.cls');
});

test('离线工程：引用合并工程引用与类型索引，标出缺失索引的损坏引用', () => {
  const roots = buildVbeTreeModel({ connected: false, offlineProjects: [offlineProject] });
  const project = roots[0]!;
  const references = category(project, 'references')!;
  assert.deepEqual(references.children.map(child => child.label), ['ADODB', 'Excel', 'Missing']);
  assert.equal(references.children.every(child => child.contextValue === 'vbeReference'), true);

  const excel = referenceNamed(project, 'Excel')!;
  assert.equal(excel.description, '1.9');
  assert.equal(excel.icon, 'book');
  assert.equal(excel.reference?.source, 'reference');
  assert.equal(excel.reference?.broken, false);
  assert.equal(excel.reference?.loaded, true);
  assert.equal(excel.reference?.bitness, 64);
  const excelDetails = excel.children.map(child => child.label);
  assert.ok(excelDetails.includes('GUID: {00020813-0000-0000-C000-000000000046}'));
  assert.ok(excelDetails.includes('版本: 1.9'));
  assert.ok(excelDetails.includes('位数: 64-bit'));
  assert.ok(excelDetails.includes('来源: 工程引用 + 类型索引'));
  assert.ok(excelDetails.includes('状态: 正常（类型索引已加载）'));

  const missing = referenceNamed(project, 'Missing')!;
  assert.equal(missing.description, '2.0 · 缺失');
  assert.equal(missing.icon, 'warning');
  assert.equal(missing.reference?.broken, true);
  assert.equal(missing.reference?.loaded, false);
  assert.ok(missing.children.some(child => child.label === '来源: 工程引用'));
  assert.ok(missing.children.some(child => child.label === '状态: 类型信息缺失（未加载匹配索引）'));

  const adodb = referenceNamed(project, 'ADODB')!;
  assert.equal(adodb.description, '2.8');
  assert.equal(adodb.icon, 'book');
  assert.equal(adodb.reference?.source, 'typeIndex');
  assert.equal(adodb.reference?.broken, false);
  assert.ok(adodb.children.some(child => child.label === '来源: 类型索引'));
  assert.ok(adodb.children.some(child => child.label === '位数: 32-bit'));
});

test('离线工程：匹配同步映射后显示已同步并保留 vbe:// 目标', () => {
  const mappings: VbeSyncMapping[] = [{
    project: 'Workbook', component: 'Module1', kind: 'standard', localUri: 'file:///workspace/workbook/Module1.bas',
    vbeUri: 'vbe:/Workbook/Module1.bas', lastSyncedHash: 'abc', lastDirection: 'localToVbe', syncedAt: 1,
  }];
  const roots = buildVbeTreeModel({ connected: false, offlineProjects: [offlineProject], syncMappings: mappings });
  const project = roots[0]!;
  const module1 = componentNamed(project, 'Module1')!;
  assert.equal(module1.synced, true);
  assert.equal(module1.description, '已同步');
  assert.equal(module1.vbeUri, 'vbe:/Workbook/Module1.bas');
  assert.equal(module1.localUri, 'file:///workspace/workbook/Module1.bas');
  assert.match(module1.tooltip ?? '', /已同步/);
  assert.equal(module1.children[0]!.uri, 'file:///workspace/workbook/Module1.bas');

  const helper = componentNamed(project, 'Helper')!;
  assert.equal(helper.synced, false);
  assert.equal(helper.description, undefined);
});

// ---------------------------------------------------------------------------
// 空输入、排序与工程隔离
// ---------------------------------------------------------------------------

test('空输入与连接模式隔离：不跨模式混入工程', () => {
  assert.deepEqual(buildVbeTreeModel(), []);
  assert.deepEqual(buildVbeTreeModel({}), []);
  assert.deepEqual(buildVbeTreeModel({ connected: true }), []);
  assert.deepEqual(buildVbeTreeModel({ connected: true, vbeProjects: [], offlineProjects: [offlineProject] }), []);
  assert.deepEqual(buildVbeTreeModel({ connected: false, vbeProjects: [liveProject], offlineProjects: [] }), []);
  assert.deepEqual(buildVbeTreeModel({ connected: false, offlineProjects: [] }), []);
});

test('多工程按名称排序，空分类省略，空工程无子节点', () => {
  const makeOffline = (name: string, root: string, components: VbeTreeProjectData['components'] = []): VbeTreeProjectData => ({
    name, root, components, references: [],
  });
  const moduleComponent = offlineProject.components.find(component => component.name === 'Module1')!;
  const roots = buildVbeTreeModel({
    connected: false,
    offlineProjects: [
      makeOffline('zeta', '/w/z', [moduleComponent]),
      makeOffline('Beta', '/w/b'),
      makeOffline('alpha', '/w/a', [moduleComponent]),
    ],
  });
  assert.deepEqual(roots.map(root => root.label), ['VBAProject (alpha)', 'VBAProject (Beta)', 'VBAProject (zeta)']);
  assert.deepEqual(roots[0]!.children.map(child => child.category), ['modules']);
  assert.deepEqual(roots[1]!.children, []);
  assert.equal(roots[0]!.children[0]!.children[0]!.uri, 'file:///workspace/workbook/Module1.bas');
  // 不同工程中的同名模块拥有不同的节点 id。
  assert.notEqual(roots[0]!.children[0]!.children[0]!.id, roots[2]!.children[0]!.children[0]!.id);

  const liveRoots = buildVbeTreeModel({
    connected: true,
    vbeProjects: [
      { name: 'Zeta', fileName: 'Zeta.xlsm', protection: 0, components: [], references: [] },
      { name: 'alpha', fileName: 'alpha.xlsm', protection: 0, components: [], references: [] },
    ],
  });
  assert.deepEqual(liveRoots.map(root => root.label), ['VBAProject (alpha)', 'VBAProject (Zeta)']);
  assert.deepEqual(liveRoots[0]!.children, []);
});

test('多工程隔离：同名模块的同步映射只作用于所属工程', () => {
  const shared = (codeHash: string): VbeProjectInfo['components'][number] => ({
    name: 'SharedMod', kind: 'standard', vbeType: 1, lineCount: 5, codeHash,
    procedures: [{ name: 'Run', kind: 'sub', startLine: 2, lineCount: 2 }],
  });
  const mappings: VbeSyncMapping[] = [{
    project: 'One', component: 'SharedMod', kind: 'standard', localUri: 'file:///one/SharedMod.bas',
    vbeUri: 'vbe:/One/SharedMod.bas', lastSyncedHash: 'h1', lastDirection: 'vbeToLocal', syncedAt: 1,
  }];
  const roots = buildVbeTreeModel({
    connected: true,
    syncMappings: mappings,
    vbeProjects: [
      { name: 'Two', fileName: 'Two.xlsm', protection: 0, components: [shared('h2')], references: [] },
      { name: 'One', fileName: 'One.xlsm', protection: 0, components: [shared('h1')], references: [] },
    ],
  });
  assert.deepEqual(roots.map(root => root.label), ['VBAProject (One)', 'VBAProject (Two)']);
  const one = componentNamed(roots[0]!, 'SharedMod')!;
  const two = componentNamed(roots[1]!, 'SharedMod')!;
  assert.equal(one.synced, true);
  assert.equal(one.description, '已同步');
  assert.equal(one.uri, 'file:///one/SharedMod.bas');
  assert.equal(one.children[0]!.uri, 'file:///one/SharedMod.bas');
  assert.equal(two.synced, false);
  assert.equal(two.description, '仅 VBE');
  assert.equal(two.uri, 'vbe:/Two/SharedMod.bas');
  assert.equal(two.children[0]!.uri, 'vbe:/Two/SharedMod.bas');
  assert.notEqual(roots[0]!.id, roots[1]!.id);

  // 离线模式同样按工程名隔离同步映射。
  const offlineRoots = buildVbeTreeModel({
    connected: false,
    syncMappings: mappings,
    offlineProjects: [
      { name: 'One', root: '/one', components: [{ name: 'SharedMod', kind: 'standard', uri: 'file:///one/SharedMod.bas', procedures: [] }], references: [] },
      { name: 'Two', root: '/two', components: [{ name: 'SharedMod', kind: 'standard', uri: 'file:///two/SharedMod.bas', procedures: [] }], references: [] },
    ],
  });
  assert.equal(componentNamed(offlineRoots[0]!, 'SharedMod')!.synced, true);
  assert.equal(componentNamed(offlineRoots[1]!, 'SharedMod')!.synced, false);
});

// ---------------------------------------------------------------------------
// VBE CodeModule 正文行号 → 本地 .bas/.cls/.frm 文件行号（含导出头 / 设计块偏移）
// ---------------------------------------------------------------------------

test('adjustLocalLineForVbeBody：.bas 的 Attribute 头与普通文件', () => {
  const withHeader = [
    'Attribute VB_Name = "Module1"',
    'Option Explicit',
    '',
    'Public Sub Main()',
    'End Sub',
  ].join('\r\n');
  assert.equal(adjustLocalLineForVbeBody(withHeader, 1), 1);
  assert.equal(adjustLocalLineForVbeBody(withHeader, 3), 3);
  assert.equal(adjustLocalLineForVbeBody(withHeader, 0), 1);

  const plain = ['Option Explicit', 'Public Sub Main()', 'End Sub'].join('\n');
  assert.equal(adjustLocalLineForVbeBody(plain, 1), 0);
  assert.equal(adjustLocalLineForVbeBody(plain, 2), 1);
  assert.equal(adjustLocalLineForVbeBody(plain, 0), 0);
});

test('adjustLocalLineForVbeBody：.frm 的 VERSION / Begin...End 设计块与 Attribute 头', () => {
  const form = [
    'VERSION 5.00',
    'Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm1 ',
    '   Caption         =   "UserForm1"',
    '   ClientHeight    =   3000',
    'End',
    'Attribute VB_Name = "UserForm1"',
    'Attribute VB_GlobalNameSpace = False',
    'Attribute VB_Creatable = False',
    'Attribute VB_PredeclaredId = True',
    'Attribute VB_Exposed = False',
    'Private Sub UserForm_Click()',
    'End Sub',
  ].join('\r\n');
  // 10 行导出头 / 设计块之后才是 VBE CodeModule 正文第 1 行。
  assert.equal(adjustLocalLineForVbeBody(form, 1), 10);
  assert.equal(adjustLocalLineForVbeBody(form, 2), 11);
});

// ---------------------------------------------------------------------------
// LSP：vbe: 虚拟文档实时解析、工程配置与同名磁盘模块替换
// ---------------------------------------------------------------------------

interface PublishedDiagnostic {
  code?: string | number | null;
  message: string;
  severity?: number;
}

interface PublishedDiagnostics {
  uri: string;
  version?: number;
  diagnostics: PublishedDiagnostic[];
}

test('LSP：vbe: 实时文档按工程配置解析并替代同名磁盘模块', async (t) => {
  const root = await fs.mkdtemp(path.join(os.tmpdir(), 'vbe-live-lsp-'));
  await fs.writeFile(path.join(root, 'vba-project.json'), JSON.stringify({
    name: 'LiveProj',
    targetBits: 32,
    constants: { LIVE_FEATURE: true },
  }), 'utf8');
  await fs.writeFile(path.join(root, 'Module1.bas'), [
    'Attribute VB_Name = "Module1"',
    'Public Function LiveValue(ByVal staleOnly As Long) As String',
    '    LiveValue = "disk"',
    'End Function',
  ].join('\r\n'), 'utf8');
  await fs.writeFile(path.join(root, 'Other.bas'), [
    'Attribute VB_Name = "Other"',
    'Public Sub DiskOnly()',
    'End Sub',
  ].join('\r\n'), 'utf8');

  const server = spawn(process.execPath, [path.resolve(__dirname, '..', 'server.bundle.js'), '--stdio'], {
    stdio: ['pipe', 'pipe', 'pipe'],
  });
  let stderr = '';
  server.stderr.on('data', chunk => { stderr += String(chunk); });
  const connection = createMessageConnection(new StreamMessageReader(server.stdout), new StreamMessageWriter(server.stdin));
  connection.listen();
  t.after(async () => {
    connection.dispose();
    server.kill();
    await new Promise<void>(resolve => {
      if (server.exitCode !== null) { resolve(); return; }
      const timer = setTimeout(resolve, 2000);
      server.once('exit', () => { clearTimeout(timer); resolve(); });
    });
    await fs.rm(root, { recursive: true, force: true });
  });

  const request = async <T>(method: string, params?: unknown): Promise<T> => {
    let timer: NodeJS.Timeout | undefined;
    try {
      return await Promise.race([
        connection.sendRequest<T>(method, params) as Promise<T>,
        new Promise<never>((_, reject) => {
          timer = setTimeout(() => reject(new Error(`LSP 请求超时：${method}${stderr ? `\n${stderr}` : ''}`)), 10000);
        }),
      ]);
    } finally {
      if (timer) { clearTimeout(timer); }
    }
  };

  const initialized = await request<{ capabilities?: unknown }>('initialize', {
    processId: process.pid,
    rootUri: pathToFileURL(root).href,
    capabilities: { workspace: { workspaceFolders: true } },
    workspaceFolders: [{ uri: pathToFileURL(root).href, name: path.basename(root) }],
  });
  assert.ok(initialized.capabilities);
  connection.sendNotification('initialized', {});
  const status = await request<{ modules: number }>('vba/projectStatus');
  assert.equal(status.modules, 2, '离线磁盘工程应索引 Module1.bas 与 Other.bas');

  const published: PublishedDiagnostics[] = [];
  const waiters: Array<{ predicate: (value: PublishedDiagnostics) => boolean; resolve: (value: PublishedDiagnostics) => void }> = [];
  connection.onNotification('textDocument/publishDiagnostics', (params: PublishedDiagnostics) => {
    published.push(params);
    for (let index = waiters.length - 1; index >= 0; index--) {
      const waiter = waiters[index]!;
      if (waiter.predicate(params)) {
        waiters.splice(index, 1);
        waiter.resolve(params);
      }
    }
  });
  const waitForDiagnostics = (predicate: (value: PublishedDiagnostics) => boolean, timeoutMs = 8000): Promise<PublishedDiagnostics> => {
    const existing = published.find(predicate);
    if (existing) { return Promise.resolve(existing); }
    return new Promise((resolve, reject) => {
      let timer: NodeJS.Timeout | undefined;
      const waiter = {
        predicate,
        resolve: (value: PublishedDiagnostics) => {
          if (timer) { clearTimeout(timer); }
          resolve(value);
        },
      };
      timer = setTimeout(() => {
        const index = waiters.indexOf(waiter);
        if (index >= 0) { waiters.splice(index, 1); }
        reject(new Error(`等待 textDocument/publishDiagnostics 超时${stderr ? `\n${stderr}` : ''}`));
      }, timeoutMs);
      waiters.push(waiter);
    });
  };

  const module1Vbe = 'vbe:/LiveProj/Module1.bas';
  const otherVbe = 'vbe:/LiveProj/Other.bas';
  const liveModule1V1 = [
    'Option Explicit',
    '#If Win32 Then',
    'Public Function LiveValue() As Long',
    '    LiveValue = 1',
    'End Function',
    '#Else',
    'Public Function Live64Only() As Long',
    '    Live64Only = 64',
    'End Function',
    '#End If',
    '#If LIVE_FEATURE Then',
    'Public Sub LiveFeatureOn()',
    '    WeightMissing = 1',
    'End Sub',
    '#End If',
  ].join('\n');
  const liveModule1V2 = [
    'Option Explicit',
    '#If Win32 Then',
    'Public Function LiveValue() As Long',
    '    LiveValue = 1',
    'End Function',
    '#End If',
    'Public Sub FreshAfterEdit()',
    '    Dim freshValue As Long',
    '    freshValue = 2',
    'End Sub',
  ].join('\n');
  const liveOther = [
    'Public Sub Caller()',
    '    Dim v As Long',
    '    v = LiveValue()',
    'End Sub',
  ].join('\n');

  connection.sendNotification('textDocument/didOpen', {
    textDocument: { uri: module1Vbe, languageId: 'vba', version: 1, text: liveModule1V1 },
  });
  const diagnosticsV1 = await waitForDiagnostics(item => item.uri === module1Vbe && item.version === 1);
  assert.ok(
    diagnosticsV1.diagnostics.some(item => item.code === 'undeclared' && item.message.includes('WeightMissing')),
    `实时 vbe: 文档应分析实时正文并报告 WeightMissing 未声明：${JSON.stringify(diagnosticsV1.diagnostics)}`,
  );

  const symbolsV1 = await request<Array<{ name: string }>>('textDocument/documentSymbol', {
    textDocument: { uri: module1Vbe },
  });
  const namesV1 = symbolsV1.map(symbol => symbol.name);
  assert.ok(namesV1.includes('LiveValue'));
  assert.ok(namesV1.includes('LiveFeatureOn'), '工程 constants 应作用于 vbe: 实时文档');
  assert.ok(!namesV1.includes('Live64Only'), '工程 targetBits=32 应排除 Win32 之外的 #Else 分支');
  assert.ok(!namesV1.includes('staleOnly'), '不应使用离线磁盘模块的陈旧正文');

  connection.sendNotification('textDocument/didOpen', {
    textDocument: { uri: otherVbe, languageId: 'vba', version: 1, text: liveOther },
  });
  const definition = await request<Array<{ uri: string; range: { start: { line: number; character: number } } }>>(
    'textDocument/definition',
    { textDocument: { uri: otherVbe }, position: { line: 2, character: 10 } },
  );
  assert.equal(definition.length, 1);
  assert.equal(definition[0]!.uri, module1Vbe);
  assert.equal(definition[0]!.range.start.line, 2, '定义应指向实时 vbe: 模块中的 LiveValue，而非同名离线磁盘模块');

  const hover = await request<{ contents?: { value?: string } | string } | null>(
    'textDocument/hover',
    { textDocument: { uri: otherVbe }, position: { line: 2, character: 10 } },
  );
  assert.ok(hover, 'hover 应返回实时模块解析结果');
  const hoverText = typeof hover!.contents === 'string' ? hover!.contents : hover!.contents?.value ?? '';
  assert.match(hoverText, /Public Function LiveValue\(\) As Long/);
  assert.ok(!hoverText.includes('staleOnly'), '不应解析到同名离线磁盘模块的签名');

  const completion = await request<Array<{ label: string; detail?: string }>>(
    'textDocument/completion',
    { textDocument: { uri: otherVbe }, position: { line: 2, character: 10 } },
  );
  const liveItem = completion.find(item => item.label === 'LiveValue');
  assert.ok(liveItem, '补全应包含实时 vbe: 模块声明的 LiveValue');
  assert.equal(liveItem!.detail, 'Public Function LiveValue() As Long');

  const references = await request<Array<{ uri: string; range: { start: { line: number; character: number } } }>>(
    'vba/context',
    { uri: otherVbe, mode: 'references', position: { line: 2, character: 10 } },
  );
  assert.ok(references.some(location => location.uri === module1Vbe && location.range.start.line === 2));
  assert.ok(references.some(location => location.uri === otherVbe && location.range.start.line === 2));

  connection.sendNotification('textDocument/didChange', {
    textDocument: { uri: module1Vbe, version: 2 },
    contentChanges: [{ text: liveModule1V2 }],
  });
  const diagnosticsV2 = await waitForDiagnostics(item => item.uri === module1Vbe && item.version === 2);
  assert.deepEqual(
    diagnosticsV2.diagnostics,
    [],
    `实时文档修改后不应保留陈旧的未声明诊断：${JSON.stringify(diagnosticsV2.diagnostics)}`,
  );
  const symbolsV2 = await request<Array<{ name: string }>>('textDocument/documentSymbol', {
    textDocument: { uri: module1Vbe },
  });
  const namesV2 = symbolsV2.map(symbol => symbol.name);
  assert.ok(namesV2.includes('FreshAfterEdit'), 'didChange 后应解析新的实时正文');
  assert.ok(namesV2.includes('LiveValue'));
  assert.ok(!namesV2.includes('LiveFeatureOn'));

  const cleared = waitForDiagnostics(item =>
    item.uri === module1Vbe && item.version === undefined && item.diagnostics.length === 0);
  connection.sendNotification('textDocument/didClose', { textDocument: { uri: module1Vbe } });
  assert.deepEqual((await cleared).diagnostics, []);

  await request('shutdown');
  connection.sendNotification('exit');
});
