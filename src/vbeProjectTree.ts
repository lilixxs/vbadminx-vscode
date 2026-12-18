import type * as vscode from 'vscode';
import type { ModuleKind } from './language/model';
import {
  buildVbeUri,
  splitVbeHeadersAndBody,
  type VbeComponentInfo,
  type VbeProjectInfo,
  type VbeReferenceInfo,
  type VbeSyncMapping,
} from './vbe/types';

/**
 * VBE 风格“工程资源管理器”侧边栏视图。
 *
 * 纯数据构建函数 `buildVbeTreeModel` 不依赖 `vscode` 模块，可在 node:test 中直接测试。
 * 视图层仅在实例化 Provider / 注册命令时才惰性加载 `vscode`，避免单测导入时解析失败。
 */

export const VBE_PROJECT_TREE_VIEW_ID = 'vbadminxProjectTree';
export const VBE_TREE_OPEN_COMMAND = 'vbadminx.vbeProjectTree.open';

export const VBE_CATEGORY_ORDER = ['documents', 'forms', 'modules', 'classes', 'references'] as const;
export type VbeTreeCategoryKey = typeof VBE_CATEGORY_ORDER[number];

/** 离线工程数据（来自语言服务器 `vba/projectTree` 请求）。 */
export interface VbeTreeProcedureData {
  name: string;
  kind: string;
  line: number;
  endLine: number;
}

export interface VbeTreeComponentData {
  name: string;
  kind: ModuleKind;
  uri: string;
  sheetName?: string;
  procedures: VbeTreeProcedureData[];
}

export interface VbeTreeReferenceData {
  name: string;
  guid: string;
  major: number;
  minor: number;
  bitness: number;
  source: 'reference' | 'typeIndex';
}

export interface VbeTreeProjectData {
  name: string;
  root: string;
  host?: string;
  targetBits?: number;
  components: VbeTreeComponentData[];
  references: VbeTreeReferenceData[];
}

export interface VbeProjectTreeResponse {
  projects: VbeTreeProjectData[];
}

/** 视图输入：已连接时使用实时 VBE 数据，未连接时使用离线 LSP 工程数据。 */
export interface VbeTreeBuildInput {
  connected?: boolean;
  vbeProjects?: VbeProjectInfo[];
  hostApp?: string;
  offlineProjects?: VbeTreeProjectData[];
  syncMappings?: VbeSyncMapping[];
}

export type VbeTreeNodeKind = 'project' | 'category' | 'component' | 'procedure' | 'reference' | 'referenceDetail';

export interface VbeTreeNodeReference {
  name: string;
  guid: string;
  major: number;
  minor: number;
  bitness: number;
  source: 'reference' | 'typeIndex' | 'vbe';
  broken: boolean;
  builtIn?: boolean;
  description?: string;
  fullPath?: string;
  /** 是否已有匹配的类型索引（离线工程用于区分“引用已加载”与“类型信息缺失”）。 */
  loaded?: boolean;
}

export interface VbeTreeNode {
  id: string;
  kind: VbeTreeNodeKind;
  label: string;
  description?: string;
  tooltip?: string;
  icon: string;
  contextValue: string;
  children: VbeTreeNode[];
  /** 点击节点时打开的目标（优先本地工作区文件，否则回退到 vbe://）。 */
  uri?: string;
  line?: number;
  endLine?: number;
  /**
   * `line` 是否为 VBE CodeModule 正文的 0-based 行号。
   * 为 true 且打开目标是本地 .bas/.cls/.frm 时，打开前需要加上导出头 / 设计块的行数偏移。
   */
  isVbeBodyLine?: boolean;
  projectName?: string;
  componentName?: string;
  componentKind?: ModuleKind;
  category?: VbeTreeCategoryKey;
  procedureKind?: string;
  sheetName?: string;
  reference?: VbeTreeNodeReference;
  connected?: boolean;
  synced?: boolean;
  vbeUri?: string;
  localUri?: string;
}

const CATEGORY_META: Record<VbeTreeCategoryKey, { label: string; zh: string; icon: string }> = {
  documents: { label: 'Microsoft Excel Objects', zh: '表格对象', icon: 'table' },
  forms: { label: 'Forms', zh: '窗体', icon: 'window' },
  modules: { label: 'Modules', zh: '模块', icon: 'file-code' },
  classes: { label: 'Class Modules', zh: '类模块', icon: 'symbol-class' },
  references: { label: 'References', zh: '引用', icon: 'references' },
};

const lower = (value: string): string => value.trim().toLowerCase();
const compareText = (a: string, b: string): number => a.toLowerCase().localeCompare(b.toLowerCase()) || a.localeCompare(b);

function categoryOfKind(kind: ModuleKind): Exclude<VbeTreeCategoryKey, 'references'> {
  if (kind === 'document') { return 'documents'; }
  if (kind === 'form') { return 'forms'; }
  if (kind === 'class') { return 'classes'; }
  return 'modules';
}

function componentIcon(kind: ModuleKind): string {
  if (kind === 'document') { return 'table'; }
  if (kind === 'form') { return 'window'; }
  if (kind === 'class') { return 'symbol-class'; }
  return 'file-code';
}

function procedureIcon(kind: string): string {
  switch (kind.toLowerCase()) {
    case 'property': return 'symbol-property';
    case 'type': return 'symbol-struct';
    case 'enum': return 'symbol-enum';
    case 'constant':
    case 'const': return 'symbol-constant';
    case 'event': return 'symbol-event';
    case 'sub':
    case 'function':
    default: return 'symbol-method';
  }
}

function procedureKindLabel(kind: string): string {
  switch (kind.toLowerCase()) {
    case 'sub': return 'Sub';
    case 'function': return 'Function';
    case 'property': return 'Property';
    case 'type': return 'Type';
    case 'enum': return 'Enum';
    case 'constant':
    case 'const': return 'Const';
    case 'event': return 'Event';
    default: return kind ? `${kind[0]!.toUpperCase()}${kind.slice(1)}` : '';
  }
}

/** 文档模块显示为 `CodeName (SheetName)`；表名与代码名相同则只显示代码名。 */
export function formatVbeComponentLabel(name: string, sheetName?: string): string {
  const trimmed = sheetName?.trim();
  if (trimmed && lower(trimmed) !== lower(name)) { return `${name} (${trimmed})`; }
  return name;
}

/**
 * 将 VBE CodeModule 正文的 1-based 行号转换为本地 .bas/.cls/.frm 文件的 0-based 行号。
 * 本地文件可能带有导出头 / 设计块（VERSION、Begin...End、Attribute、MultiUse 等），
 * 这些行在 VBE CodeModule 中不存在，因此跳转前需要加上头行数偏移。
 */
export function adjustLocalLineForVbeBody(fileText: string, vbeLineOneBased: number): number {
  const { header, eol } = splitVbeHeadersAndBody(fileText);
  const headerLines = header ? header.split(eol).length : 0;
  const bodyLine = Number.isFinite(vbeLineOneBased) ? Math.max(0, Math.floor(vbeLineOneBased) - 1) : 0;
  return headerLines + bodyLine;
}

function categoryId(projectId: string, category: VbeTreeCategoryKey): string {
  return `${projectId}/category:${category}`;
}

function findMapping(
  mappings: VbeSyncMapping[],
  projectName: string,
  componentName: string,
  kind?: ModuleKind,
  localUri?: string,
): VbeSyncMapping | undefined {
  const project = lower(projectName);
  const component = lower(componentName);
  const sameComponent = mappings.filter(mapping => lower(mapping.project) === project && lower(mapping.component) === component);
  const byLocal = localUri ? mappings.find(mapping => mapping.localUri !== undefined && lower(mapping.localUri) === lower(localUri)) : undefined;
  const pool = sameComponent.length ? sameComponent : byLocal ? [byLocal] : [];
  if (!pool.length) { return undefined; }
  if (kind) { return pool.find(mapping => mapping.kind === kind) ?? pool[0]; }
  return pool[0];
}

function makeProjectNode(projectId: string, label: string, description: string, tooltip: string, connected: boolean, projectName: string, children: VbeTreeNode[]): VbeTreeNode {
  return {
    id: projectId,
    kind: 'project',
    label,
    description,
    tooltip,
    icon: 'folder-library',
    contextValue: 'vbeProject',
    children,
    projectName,
    connected,
  };
}

function makeCategoryNode(projectId: string, projectName: string, category: VbeTreeCategoryKey, children: VbeTreeNode[], connected: boolean): VbeTreeNode {
  const meta = CATEGORY_META[category];
  return {
    id: categoryId(projectId, category),
    kind: 'category',
    label: meta.label,
    tooltip: `${meta.label}（${meta.zh}）`,
    icon: meta.icon,
    contextValue: 'vbeCategory',
    category,
    children,
    projectName,
    connected,
  };
}

function makeReferenceDetailNode(referenceNodeId: string, key: string, title: string, value: string): VbeTreeNode {
  return {
    id: `${referenceNodeId}/detail:${key}`,
    kind: 'referenceDetail',
    label: `${title}: ${value}`,
    tooltip: `${title}: ${value}`,
    icon: 'info',
    contextValue: 'vbeReferenceDetail',
    children: [],
  };
}

function referenceTooltip(reference: VbeTreeNodeReference): string {
  const lines = [
    reference.name,
    `GUID: ${reference.guid || '（无）'}`,
    `版本: ${reference.major}.${reference.minor}`,
    `位数: ${reference.bitness ? `${reference.bitness}-bit` : '未知'}`,
  ];
  if (reference.fullPath) { lines.push(`路径: ${reference.fullPath}`); }
  if (reference.description) { lines.push(`说明: ${reference.description}`); }
  lines.push(`状态: ${reference.broken ? '损坏 / 缺失' : reference.builtIn ? '内建' : '正常'}`);
  return lines.join('\n');
}

function buildLiveReferenceNode(projectId: string, projectName: string, reference: VbeReferenceInfo, index: number): VbeTreeNode {
  const id = `${categoryId(projectId, 'references')}/reference:${index}:${encodeURIComponent(reference.name)}`;
  const detail: VbeTreeNodeReference = {
    name: reference.name,
    guid: reference.guid,
    major: reference.major,
    minor: reference.minor,
    bitness: 0,
    source: 'vbe',
    broken: reference.isBroken,
    builtIn: reference.builtIn,
    description: reference.description,
    fullPath: reference.fullPath,
    loaded: !reference.isBroken,
  };
  const children: VbeTreeNode[] = [
    makeReferenceDetailNode(id, 'guid', 'GUID', reference.guid || '（无）'),
    makeReferenceDetailNode(id, 'version', '版本', `${reference.major}.${reference.minor}`),
    makeReferenceDetailNode(id, 'bitness', '位数', '未知'),
  ];
  if (reference.fullPath) { children.push(makeReferenceDetailNode(id, 'path', '路径', reference.fullPath)); }
  children.push(makeReferenceDetailNode(id, 'status', '状态', reference.isBroken ? '损坏 / 缺失' : reference.builtIn ? '内建' : '正常'));
  if (reference.description) { children.push(makeReferenceDetailNode(id, 'description', '说明', reference.description)); }
  return {
    id,
    kind: 'reference',
    label: reference.name,
    description: reference.isBroken ? '损坏' : `${reference.major}.${reference.minor}`,
    tooltip: referenceTooltip(detail),
    icon: reference.isBroken ? 'warning' : 'book',
    contextValue: 'vbeReference',
    children,
    projectName,
    connected: true,
    reference: detail,
  };
}

function buildLiveComponentNode(
  project: VbeProjectInfo,
  projectId: string,
  component: VbeComponentInfo,
  index: number,
  mappings: VbeSyncMapping[],
  localUri: string | undefined,
): VbeTreeNode {
  const category = categoryOfKind(component.kind);
  const id = `${categoryId(projectId, category)}/component:${index}:${encodeURIComponent(component.name)}`;
  const mapping = findMapping(mappings, project.name, component.name, component.kind);
  const resolvedLocal = mapping?.localUri ?? localUri;
  const vbeUri = mapping?.vbeUri ?? buildVbeUri(project.name, component.name, component.kind);
  const hashMatches = mapping?.localUri !== undefined
    && (!component.codeHash || !mapping.lastSyncedHash || component.codeHash === mapping.lastSyncedHash);
  const synced = hashMatches;
  const sheetName = component.sheetName;
  const label = formatVbeComponentLabel(component.name, sheetName);
  const description = synced ? '已同步' : resolvedLocal ? '待同步' : '仅 VBE';
  const targetUri = resolvedLocal ?? vbeUri;
  const procedures = [...(component.procedures ?? [])]
    .sort((a, b) => a.startLine - b.startLine || compareText(a.name, b.name))
    .map((procedure, procedureIndex) => {
      const line = procedure.startLine > 0 ? procedure.startLine - 1 : 0;
      return {
        id: `${id}/procedure:${procedureIndex}:${encodeURIComponent(procedure.name)}`,
        kind: 'procedure' as const,
        label: procedure.name,
        description: procedureKindLabel(procedure.kind),
        tooltip: `${procedure.name} (${procedureKindLabel(procedure.kind)})\n第 ${line + 1} 行`,
        icon: procedureIcon(procedure.kind),
        contextValue: 'vbeProcedure',
        children: [],
        uri: targetUri,
        line,
        endLine: line + Math.max(0, procedure.lineCount - 1),
        isVbeBodyLine: true,
        projectName: project.name,
        componentName: component.name,
        componentKind: component.kind,
        procedureKind: procedure.kind,
        connected: true,
        synced,
        vbeUri,
        localUri: resolvedLocal,
      };
    });
  const tooltip = [
    label,
    `项目: ${project.name}`,
    `VBE: ${vbeUri}`,
    `本地: ${resolvedLocal ?? '（未映射）'}`,
    `同步: ${synced ? '已同步' : resolvedLocal ? '待同步' : '仅 VBE'}`,
  ].join('\n');
  return {
    id,
    kind: 'component',
    label,
    description,
    tooltip,
    icon: componentIcon(component.kind),
    contextValue: `vbeComponent:${component.kind}`,
    children: procedures,
    uri: targetUri,
    projectName: project.name,
    componentName: component.name,
    componentKind: component.kind,
    category,
    sheetName,
    connected: true,
    synced,
    vbeUri,
    localUri: resolvedLocal,
  };
}

function buildLiveProject(project: VbeProjectInfo, index: number, input: VbeTreeBuildInput, mappings: VbeSyncMapping[]): VbeTreeNode {
  const projectId = `live:project:${index}:${encodeURIComponent(project.name)}`;
  const offlineProject = (input.offlineProjects ?? []).find(item => lower(item.name) === lower(project.name));
  const grouped: Record<Exclude<VbeTreeCategoryKey, 'references'>, VbeTreeNode[]> = { documents: [], forms: [], modules: [], classes: [] };

  const components = [...project.components].sort((a, b) =>
    (a.kind === b.kind ? 0 : categoryOfKind(a.kind).localeCompare(categoryOfKind(b.kind)))
    || compareText(a.name, b.name));
  components.forEach((component, componentIndex) => {
    const offlineComponent = offlineProject?.components.find(item => lower(item.name) === lower(component.name) && item.kind === component.kind)
      ?? offlineProject?.components.find(item => lower(item.name) === lower(component.name));
    const category = categoryOfKind(component.kind);
    grouped[category].push(buildLiveComponentNode(project, projectId, component, componentIndex, mappings, offlineComponent?.uri));
  });

  const references = [...project.references]
    .map((reference, referenceIndex) => ({ reference, referenceIndex }))
    .sort((a, b) => compareText(a.reference.name, b.reference.name) || a.referenceIndex - b.referenceIndex)
    .map(({ reference, referenceIndex }) => buildLiveReferenceNode(projectId, project.name, reference, referenceIndex));

  const children: VbeTreeNode[] = [];
  for (const category of VBE_CATEGORY_ORDER) {
    const categoryChildren = category === 'references' ? references : grouped[category];
    if (categoryChildren.length) { children.push(makeCategoryNode(projectId, project.name, category, categoryChildren, true)); }
  }

  const description = `已连接 VBE${project.fileName ? ` · ${project.fileName}` : ''}`;
  const tooltip = [
    `VBAProject (${project.name})`,
    '状态: 已连接 VBE',
    input.hostApp ? `宿主: ${input.hostApp}` : undefined,
    project.fileName ? `工作簿: ${project.fileName}` : undefined,
    `保护: ${project.protection === 1 ? '已锁定' : '无'}`,
    `模块: ${project.components.length}`,
  ].filter((line): line is string => line !== undefined).join('\n');
  return makeProjectNode(projectId, `VBAProject (${project.name})`, description, tooltip, true, project.name, children);
}

function normalizedGuid(guid: string): string {
  return guid.replace(/[{}]/g, '').trim().toLowerCase();
}

function sameOfflineReference(a: VbeTreeReferenceData, b: VbeTreeReferenceData): boolean {
  const guidA = normalizedGuid(a.guid);
  const guidB = normalizedGuid(b.guid);
  const identity = guidA && guidB ? guidA === guidB : lower(a.name) === lower(b.name);
  return identity && a.major === b.major && a.minor === b.minor && a.bitness === b.bitness;
}

function buildOfflineReferenceNode(
  projectId: string,
  projectName: string,
  entry: { reference: VbeTreeReferenceData; index?: VbeTreeReferenceData; loaded: boolean; broken: boolean },
  index: number,
): VbeTreeNode {
  const { reference, loaded, broken } = entry;
  const id = `${categoryId(projectId, 'references')}/reference:${index}:${encodeURIComponent(reference.name)}`;
  const matchedIndex = entry.index ?? (reference.source === 'typeIndex' ? reference : undefined);
  const sourceLabel = reference.source === 'reference'
    ? (loaded ? '工程引用 + 类型索引' : '工程引用')
    : '类型索引';
  const detail: VbeTreeNodeReference = {
    name: reference.name,
    guid: reference.guid || matchedIndex?.guid || '',
    major: reference.major,
    minor: reference.minor,
    bitness: reference.bitness,
    source: reference.source,
    broken,
    loaded,
  };
  const children: VbeTreeNode[] = [
    makeReferenceDetailNode(id, 'guid', 'GUID', detail.guid || '（无）'),
    makeReferenceDetailNode(id, 'version', '版本', `${detail.major}.${detail.minor}`),
    makeReferenceDetailNode(id, 'bitness', '位数', `${detail.bitness}-bit`),
    makeReferenceDetailNode(id, 'source', '来源', sourceLabel),
    makeReferenceDetailNode(id, 'status', '状态', broken ? '类型信息缺失（未加载匹配索引）' : loaded && reference.source === 'reference' ? '正常（类型索引已加载）' : '正常（已加载类型索引）'),
  ];
  const tooltip = [
    detail.name,
    `GUID: ${detail.guid || '（无）'}`,
    `版本: ${detail.major}.${detail.minor}`,
    `位数: ${detail.bitness}-bit`,
    `来源: ${sourceLabel}`,
    `状态: ${broken ? '损坏 / 类型信息缺失' : '正常'}`,
  ].join('\n');
  return {
    id,
    kind: 'reference',
    label: reference.name,
    description: broken ? `${reference.major}.${reference.minor} · 缺失` : `${reference.major}.${reference.minor}`,
    tooltip,
    icon: broken ? 'warning' : 'book',
    contextValue: 'vbeReference',
    children,
    projectName,
    connected: false,
    reference: detail,
  };
}

function buildOfflineReferenceNodes(project: VbeTreeProjectData, projectId: string): VbeTreeNode[] {
  const references = project.references ?? [];
  const consumedIndexes = new Set<number>();
  const entries: Array<{ reference: VbeTreeReferenceData; index?: VbeTreeReferenceData; loaded: boolean; broken: boolean }> = [];
  references.forEach((reference, referenceIndex) => {
    if (reference.source !== 'reference') { return; }
    const matchIndex = references.findIndex((candidate, candidateIndex) =>
      candidateIndex !== referenceIndex
      && candidate.source === 'typeIndex'
      && !consumedIndexes.has(candidateIndex)
      && sameOfflineReference(reference, candidate));
    if (matchIndex >= 0) {
      consumedIndexes.add(matchIndex);
      entries.push({ reference, index: references[matchIndex]!, loaded: true, broken: false });
    } else {
      entries.push({ reference, loaded: false, broken: true });
    }
  });
  references.forEach((reference, referenceIndex) => {
    if (reference.source === 'typeIndex' && !consumedIndexes.has(referenceIndex)) {
      entries.push({ reference, index: reference, loaded: true, broken: false });
    }
  });
  entries.sort((a, b) => compareText(a.reference.name, b.reference.name)
    || a.reference.major - b.reference.major
    || a.reference.minor - b.reference.minor
    || a.reference.source.localeCompare(b.reference.source));
  return entries.map((entry, index) => buildOfflineReferenceNode(projectId, project.name, entry, index));
}

function buildOfflineComponentNode(
  project: VbeTreeProjectData,
  projectId: string,
  component: VbeTreeComponentData,
  index: number,
  mappings: VbeSyncMapping[],
): VbeTreeNode {
  const category = categoryOfKind(component.kind);
  const id = `${categoryId(projectId, category)}/component:${index}:${encodeURIComponent(component.name)}`;
  const mapping = findMapping(mappings, project.name, component.name, component.kind, component.uri);
  const vbeUri = mapping?.vbeUri ?? (project.root ? buildVbeUri(project.name, component.name, component.kind) : undefined);
  const localUri = component.uri;
  const synced = mapping?.localUri !== undefined;
  const label = formatVbeComponentLabel(component.name, component.sheetName);
  const procedures = [...(component.procedures ?? [])]
    .sort((a, b) => a.line - b.line || compareText(a.name, b.name))
    .map((procedure, procedureIndex) => {
      const line = Math.max(0, procedure.line);
      return {
        id: `${id}/procedure:${procedureIndex}:${encodeURIComponent(procedure.name)}`,
        kind: 'procedure' as const,
        label: procedure.name,
        description: procedureKindLabel(procedure.kind),
        tooltip: `${procedure.name} (${procedureKindLabel(procedure.kind)})\n第 ${line + 1} 行`,
        icon: procedureIcon(procedure.kind),
        contextValue: 'vbeProcedure',
        children: [],
        uri: localUri,
        line,
        endLine: Math.max(line, procedure.endLine),
        projectName: project.name,
        componentName: component.name,
        componentKind: component.kind,
        procedureKind: procedure.kind,
        connected: false,
        synced,
        vbeUri,
        localUri,
      };
    });
  const tooltip = [
    label,
    `项目: ${project.name}`,
    `本地: ${localUri}`,
    `VBE: ${vbeUri ?? '（未映射）'}`,
    `同步: ${synced ? `已同步（${mapping?.vbeUri ?? 'vbe://'}）` : '未映射到 VBE'}`,
  ].join('\n');
  return {
    id,
    kind: 'component',
    label,
    description: synced ? '已同步' : undefined,
    tooltip,
    icon: componentIcon(component.kind),
    contextValue: `vbeComponent:${component.kind}`,
    children: procedures,
    uri: localUri,
    projectName: project.name,
    componentName: component.name,
    componentKind: component.kind,
    category,
    sheetName: component.sheetName,
    connected: false,
    synced,
    vbeUri,
    localUri,
  };
}

function buildOfflineProject(project: VbeTreeProjectData, index: number, mappings: VbeSyncMapping[]): VbeTreeNode {
  const projectId = `offline:project:${index}:${encodeURIComponent(project.name)}`;
  const grouped: Record<Exclude<VbeTreeCategoryKey, 'references'>, VbeTreeNode[]> = { documents: [], forms: [], modules: [], classes: [] };

  const components = [...project.components].sort((a, b) =>
    (a.kind === b.kind ? 0 : categoryOfKind(a.kind).localeCompare(categoryOfKind(b.kind)))
    || compareText(a.name, b.name)
    || compareText(a.uri, b.uri));
  components.forEach((component, componentIndex) => {
    grouped[categoryOfKind(component.kind)].push(buildOfflineComponentNode(project, projectId, component, componentIndex, mappings));
  });

  const references = buildOfflineReferenceNodes(project, projectId);
  const children: VbeTreeNode[] = [];
  for (const category of VBE_CATEGORY_ORDER) {
    const categoryChildren = category === 'references' ? references : grouped[category];
    if (categoryChildren.length) { children.push(makeCategoryNode(projectId, project.name, category, categoryChildren, false)); }
  }

  const description = `离线工程${project.root ? ` · ${project.root}` : ''}`;
  const tooltip = [
    `VBAProject (${project.name})`,
    '状态: 离线工程',
    project.root ? `根目录: ${project.root}` : undefined,
    project.host ? `宿主: ${project.host}` : undefined,
    project.targetBits ? `目标位数: ${project.targetBits}-bit` : undefined,
    `模块: ${project.components.length}`,
  ].filter((line): line is string => line !== undefined).join('\n');
  return makeProjectNode(projectId, `VBAProject (${project.name})`, description, tooltip, false, project.name, children);
}

/**
 * 纯树模型构建：已连接 VBE 时使用实时工程数据，离线时使用语言服务器工程索引。
 * 输入为空时返回空数组；领域隔离（不同工程之间不串数据）。
 */
export function buildVbeTreeModel(input: VbeTreeBuildInput = {}): VbeTreeNode[] {
  const mappings = input.syncMappings ?? [];
  if (input.connected === true) {
    const projects = [...(input.vbeProjects ?? [])]
      .sort((a, b) => compareText(a.name, b.name) || compareText(a.fileName, b.fileName));
    return projects.map((project, index) => buildLiveProject(project, index, input, mappings));
  }
  const projects = [...(input.offlineProjects ?? [])]
    .sort((a, b) => compareText(a.name, b.name) || compareText(a.root, b.root));
  return projects.map((project, index) => buildOfflineProject(project, index, mappings));
}

// ---------------------------------------------------------------------------
// VS Code 视图层（惰性加载 vscode，保证纯构建函数可在 node:test 中导入）
// ---------------------------------------------------------------------------

type VscodeApi = typeof import('vscode');
let cachedVscode: VscodeApi | undefined;

function getVscode(): VscodeApi {
  if (!cachedVscode) {
    // eslint-disable-next-line @typescript-eslint/no-require-imports
    cachedVscode = require('vscode') as VscodeApi;
  }
  return cachedVscode;
}

export interface VbeProjectTreeState {
  connected: boolean;
  projects: VbeProjectInfo[];
  hostApp?: string;
}

export interface VbeProjectTreeDeps {
  /** 返回当前 VBE 连接状态与实时工程列表；未提供或 connected=false 时显示离线工程。 */
  getVbeState?: () => VbeProjectTreeState | undefined;
  /** 返回当前 VBE 与本地工作区的同步映射。 */
  getSyncMappings?: () => VbeSyncMapping[];
  /** 向语言服务器请求 `vba/projectTree`；未提供时尝试复用已启动的 LanguageClient。 */
  projectTreeRequest?: () => Promise<VbeProjectTreeResponse | undefined>;
  /** 外部状态变化事件（VBE 连接/断开、同步完成等）；触发后防抖刷新。 */
  onDidChange?: vscode.Event<void>;
  /** 可选的 `vbe:` URI 打开处理器（例如由同步层提供的虚拟文档内容）。 */
  openVbeUri?: (uri: vscode.Uri, line?: number) => Promise<void> | void;
}

async function defaultProjectTreeRequest(): Promise<VbeProjectTreeResponse | undefined> {
  try {
    const loader = require('./languageClient') as typeof import('./languageClient');
    const client = loader.getLanguageClient();
    if (!client) { return undefined; }
    return await client.sendRequest<VbeProjectTreeResponse>('vba/projectTree');
  } catch {
    return undefined;
  }
}

async function openVbeTreeTarget(target: string, line: number | undefined, deps: VbeProjectTreeDeps, isVbeBodyLine = false): Promise<void> {
  const api = getVscode();
  let uri: vscode.Uri;
  try { uri = api.Uri.parse(target); } catch { return; }
  try {
    if (uri.scheme === 'vbe') {
      if (deps.openVbeUri) { await deps.openVbeUri(uri, line); return; }
    }
    const document = await api.workspace.openTextDocument(uri);
    const options: vscode.TextDocumentShowOptions = { preview: true, preserveFocus: false };
    if (line !== undefined && line >= 0) {
      const localLine = isVbeBodyLine && uri.scheme !== 'vbe'
        ? adjustLocalLineForVbeBody(document.getText(), line + 1)
        : Math.max(0, Math.floor(line));
      const position = new api.Position(localLine, 0);
      options.selection = new api.Range(position, position);
    }
    await api.window.showTextDocument(document, options);
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);
    void api.window.showErrorMessage(`无法打开 VBE 树项：${target}（${message}）`);
  }
}

export class VbeProjectTreeProvider implements vscode.TreeDataProvider<VbeTreeNode> {
  private readonly emitter: vscode.EventEmitter<VbeTreeNode | undefined>;
  readonly onDidChangeTreeData: vscode.Event<VbeTreeNode | undefined>;
  private readonly stateListener: vscode.Disposable | undefined;
  private roots: VbeTreeNode[] = [];
  private loaded = false;
  private loading: Promise<void> | undefined;
  private refreshTimer: ReturnType<typeof setTimeout> | undefined;
  private disposed = false;
  private connected = false;
  private hostApp: string | undefined;
  private vbeProjects: VbeProjectInfo[] = [];
  private syncMappings: VbeSyncMapping[] = [];
  private offlineProjects: VbeTreeProjectData[] = [];

  constructor(private readonly deps: VbeProjectTreeDeps = {}) {
    const api = getVscode();
    this.emitter = new api.EventEmitter<VbeTreeNode | undefined>();
    this.onDidChangeTreeData = this.emitter.event;
    if (deps.onDidChange) { this.stateListener = deps.onDidChange(() => { this.scheduleRefresh(); }); }
  }

  async getChildren(node?: VbeTreeNode): Promise<VbeTreeNode[]> {
    if (node) { return node.children; }
    await this.load();
    return this.roots;
  }

  getTreeItem(node: VbeTreeNode): vscode.TreeItem {
    const api = getVscode();
    const expanded = node.kind === 'project' || node.kind === 'category';
    const collapsible = node.children.length
      ? (expanded ? api.TreeItemCollapsibleState.Expanded : api.TreeItemCollapsibleState.Collapsed)
      : api.TreeItemCollapsibleState.None;
    const item = new api.TreeItem(node.label, collapsible);
    item.id = node.id;
    item.description = node.description;
    item.tooltip = node.tooltip ?? node.label;
    item.contextValue = node.contextValue;
    item.iconPath = new api.ThemeIcon(node.icon);
    if (node.uri) {
      if (/^file:/i.test(node.uri)) { item.resourceUri = api.Uri.parse(node.uri); }
      item.command = { command: VBE_TREE_OPEN_COMMAND, title: '打开', arguments: [node.uri, node.line, node.isVbeBodyLine === true] };
    }
    return item;
  }

  getParent(node: VbeTreeNode): VbeTreeNode | undefined {
    const find = (nodes: VbeTreeNode[], parent: VbeTreeNode | undefined): VbeTreeNode | undefined => {
      for (const item of nodes) {
        if (item === node) { return parent; }
        const found = find(item.children, item);
        if (found !== undefined) { return found; }
      }
      return undefined;
    };
    return find(this.roots, undefined);
  }

  async refresh(): Promise<void> {
    if (this.disposed) { return; }
    if (this.loading) { await this.loading.catch(() => undefined); }
    if (this.disposed) { return; }
    this.loading = this.reload().finally(() => { this.loading = undefined; });
    await this.loading;
    if (!this.disposed) { this.emitter.fire(undefined); }
  }

  scheduleRefresh(delay = 250): void {
    if (this.disposed) { return; }
    if (this.refreshTimer) { clearTimeout(this.refreshTimer); }
    this.refreshTimer = setTimeout(() => {
      this.refreshTimer = undefined;
      void this.refresh();
    }, delay);
  }

  /** 由 VBE 桥接层直接推送实时状态（避免每次刷新都走回调）。 */
  setVbeState(state: VbeProjectTreeState): void {
    if (this.disposed) { return; }
    this.connected = state.connected;
    this.vbeProjects = state.projects;
    this.hostApp = state.hostApp;
    this.syncMappings = this.deps.getSyncMappings?.() ?? this.syncMappings;
    this.rebuild();
    this.loaded = true;
    this.emitter.fire(undefined);
  }

  private rebuild(): void {
    this.roots = buildVbeTreeModel({
      connected: this.connected,
      vbeProjects: this.vbeProjects,
      hostApp: this.hostApp,
      offlineProjects: this.offlineProjects,
      syncMappings: this.syncMappings,
    });
  }

  private async load(): Promise<void> {
    if (this.loaded) { return; }
    if (!this.loading) { this.loading = this.reload().finally(() => { this.loading = undefined; }); }
    await this.loading;
  }

  private async reload(): Promise<void> {
    if (this.disposed) { return; }
    const state = this.deps.getVbeState?.();
    this.connected = state?.connected ?? false;
    this.vbeProjects = state?.projects ?? [];
    this.hostApp = state?.hostApp;
    this.syncMappings = this.deps.getSyncMappings?.() ?? [];
    let offline: VbeTreeProjectData[] = [];
    if (!this.connected) {
      try {
        const request = this.deps.projectTreeRequest ?? defaultProjectTreeRequest;
        const response = await request();
        offline = response?.projects ?? [];
      } catch {
        offline = [];
      }
    }
    if (this.disposed) { return; }
    this.offlineProjects = offline;
    this.rebuild();
    this.loaded = true;
  }

  dispose(): void {
    if (this.disposed) { return; }
    this.disposed = true;
    if (this.refreshTimer) { clearTimeout(this.refreshTimer); this.refreshTimer = undefined; }
    this.stateListener?.dispose();
    this.emitter.dispose();
  }
}

export interface VbeProjectTreeRegistration {
  provider: VbeProjectTreeProvider;
  view: vscode.TreeView<VbeTreeNode>;
  refresh: () => Promise<void>;
}

export function registerVbeProjectTree(
  context: vscode.ExtensionContext,
  deps: VbeProjectTreeDeps = {},
): VbeProjectTreeRegistration {
  const api = getVscode();
  const provider = new VbeProjectTreeProvider(deps);
  const view = api.window.createTreeView(VBE_PROJECT_TREE_VIEW_ID, {
    treeDataProvider: provider,
    showCollapseAll: true,
    canSelectMany: false,
  });
  const openCommand = api.commands.registerCommand(VBE_TREE_OPEN_COMMAND, async (target: string, line?: number, isVbeBodyLine?: boolean) => {
    await openVbeTreeTarget(target, line, deps, isVbeBodyLine === true);
  });
  const refreshCommand = api.commands.registerCommand('vbadminx.vbeProjectTree.refresh', () => provider.refresh());
  const focusCommand = api.commands.registerCommand('vbadminx.vbeProjectTree.focus', async () => {
    await api.commands.executeCommand(`${VBE_PROJECT_TREE_VIEW_ID}.focus`);
  });
  const saveWatcher = api.workspace.onDidSaveTextDocument(document => {
    if (/vba/i.test(document.languageId) || /\.(?:bas|cls|frm)$/i.test(document.uri.fsPath)) { provider.scheduleRefresh(); }
  });
  context.subscriptions.push(view, provider, openCommand, refreshCommand, focusCommand, saveWatcher);
  const refresh = (): Promise<void> => provider.refresh();
  void provider.refresh();
  return { provider, view, refresh };
}
