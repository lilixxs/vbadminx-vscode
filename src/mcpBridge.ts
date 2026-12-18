import { randomBytes, timingSafeEqual } from 'node:crypto';
import { createServer, type IncomingMessage, type Server, type ServerResponse } from 'node:http';
import path from 'node:path';
import type * as vscode from 'vscode';
import type { LanguageClient } from 'vscode-languageclient/node';
import type { Location, SymbolInformation } from 'vscode-languageserver/node';
import { parseFormDesign, type FormDesign } from './formDesign';
import { vbeSnapshotToFormDesign } from './formDesigner';
import { formatVba, type FormatOptions } from './language/formatter';
import { inferFormDesignFromCode } from './formInfer';
import {
  buildVbeUri,
  computeVbeHash,
  kindToExtension,
  parseVbeUri,
  type VbeBridgeTransport,
  type VbeComponentCodeResult,
  type VbeComponentInfo,
  type VbeComponentKind,
  type VbeFormDesignerSnapshot,
  type VbeProjectInfo,
  type VbeSyncConflict,
  type VbeSyncMapping,
} from './vbe/types';
import type { McpServerInfo, VbadminxApi, VbeSyncProvider } from './api';

export const MCP_SERVER_NAME = 'vbadminx-mcp';
export const MCP_SERVER_VERSION = '1.0.0';
export const MCP_PROTOCOL_VERSION = '2025-03-26';
export const MCP_PROVIDER_ID = 'vbadminx-mcp';
export const MCP_MODULE_RESOURCE_TEMPLATE = 'vba://module/{project}/{name}';
export const MAX_MCP_BODY_BYTES = 4 * 1024 * 1024;

export type JsonRpcId = string | number | null;

export interface JsonRpcSuccess {
  jsonrpc: '2.0';
  id: JsonRpcId;
  result: unknown;
}

export interface JsonRpcFailure {
  jsonrpc: '2.0';
  id: JsonRpcId;
  error: { code: number; message: string; data?: unknown };
}

export type JsonRpcResponse = JsonRpcSuccess | JsonRpcFailure;

export const JsonRpcErrorCode = {
  ParseError: -32700,
  InvalidRequest: -32600,
  MethodNotFound: -32601,
  InvalidParams: -32602,
  InternalError: -32603,
  ServerError: -32000,
} as const;

export class JsonRpcError extends Error {
  constructor(readonly code: number, message: string, readonly data?: unknown) {
    super(message);
    this.name = 'JsonRpcError';
  }
}

export interface McpToolDefinition {
  name: string;
  description: string;
  inputSchema: Record<string, unknown>;
}

export const MCP_TOOLS: readonly McpToolDefinition[] = [
  {
    name: 'vba_get_project_tree',
    description: 'List VBA projects and their modules (`name`, `kind`, `uri`, `relativePath`, `lineCount`). Use this before reading or editing modules.',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      properties: {
        project: { type: 'string', description: 'Optional project name or root path filter.' },
      },
    },
  },
  {
    name: 'vba_read_module',
    description: 'Read the full UTF-8 source text of a VBA module (.bas/.cls/.frm). Identify it by project and module name, relative path, or file URI.',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      required: ['module'],
      properties: {
        project: { type: 'string', description: 'Optional project name or root path.' },
        module: { type: 'string', description: 'Module name, relative path (e.g. 模块/Demo.bas), or file URI.' },
      },
    },
  },
  {
    name: 'vba_write_module',
    description: 'Overwrite an existing VBA module file with new UTF-8 source text. Preserves no automatic formatting; format before writing if required.',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      required: ['module', 'code'],
      properties: {
        project: { type: 'string', description: 'Optional project name or root path.' },
        module: { type: 'string', description: 'Module name, relative path, or file URI.' },
        code: { type: 'string', description: 'Complete new module source text.' },
      },
    },
  },
  {
    name: 'vba_format_module',
    description: 'Format VBA module source with VBAdminx formatter options (indent 4 spaces by default, keyword case normalization). Returns formatted code; set `write: true` to persist it.',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      required: ['module'],
      properties: {
        project: { type: 'string', description: 'Optional project name or root path.' },
        module: { type: 'string', description: 'Module name, relative path, or file URI.' },
        options: { type: 'object', description: 'Optional formatter options: tabSize, insertSpaces, keywordCase, lineWrap, reorderDeclarations, formatDesign.' },
        write: { type: 'boolean', description: 'Write formatted code back to the module file (default false).' },
      },
    },
  },
  {
    name: 'vba_get_diagnostics',
    description: 'Return syntax and semantic diagnostics (VBAdminx project diagnostics plus analyzer diagnostics) for one module, one project, or the whole workspace.',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      properties: {
        project: { type: 'string', description: 'Optional project name or root path filter.' },
        module: { type: 'string', description: 'Optional module name, relative path, or file URI filter.' },
      },
    },
  },
  {
    name: 'vba_search_symbols',
    description: 'Search VBA symbols (procedures, functions, properties, variables, constants, types) by name across projects.',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      required: ['query'],
      properties: {
        query: { type: 'string', description: 'Case-insensitive symbol name substring.' },
        project: { type: 'string', description: 'Optional project name or root path filter.' },
        limit: { type: 'integer', minimum: 1, maximum: 500, description: 'Maximum number of symbols to return (default 100).' },
      },
    },
  },
  {
    name: 'vba_find_references',
    description: 'Find resolved references to the symbol at a 0-based source position (line and character), optionally excluding the declaration.',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      required: ['uri', 'line', 'character'],
      properties: {
        uri: { type: 'string', description: 'Module file URI.' },
        line: { type: 'integer', minimum: 0, description: '0-based line number.' },
        character: { type: 'integer', minimum: 0, description: '0-based character offset inside the symbol identifier.' },
        includeDeclaration: { type: 'boolean', description: 'Include the declaration itself (default true).' },
      },
    },
  },
  {
    name: 'vba_run_macro',
    description: 'Run a VBA procedure in the connected VBE host. Requires the VS Code VBE bridge and workspace trust.',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      required: ['project', 'component', 'procedure'],
      properties: {
        project: { type: 'string', description: 'VBA project name.' },
        component: { type: 'string', description: 'Module/component containing the procedure.' },
        procedure: { type: 'string', description: 'Procedure name.' },
        args: { type: 'array', description: 'Optional positional arguments.' },
      },
    },
  },
  {
    name: 'vba_evaluate_immediate',
    description: 'Evaluate an expression in the Immediate Window of the connected VBE host. Requires the VS Code VBE bridge and workspace trust.',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      required: ['project', 'expression'],
      properties: {
        project: { type: 'string', description: 'VBA project name.' },
        expression: { type: 'string', description: 'VBA expression to evaluate.' },
      },
    },
  },
  {
    name: 'vba_get_form_design',
    description: 'Parse the design section of a VBA UserForm (.frm) module and return its root control and child controls/properties. Falls back to code inference and marks `inferred: true` when no design section exists.',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      required: ['module'],
      properties: {
        project: { type: 'string', description: 'Optional project name or root path.' },
        module: { type: 'string', description: 'Form module name, relative path, or file URI.' },
      },
    },
  },
  {
    name: 'vba_update_form_control',
    description: 'Update properties of a form control (or the form itself with controlName `__FORM__`) in a .frm design section. In the VS Code bridge this edits the module file offline; standalone mode does the same.',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      required: ['module', 'controlName', 'properties'],
      properties: {
        project: { type: 'string', description: 'Optional project name or root path.' },
        module: { type: 'string', description: 'Form module name, relative path, or file URI.' },
        controlName: { type: 'string', description: 'Control name inside the form design, or __FORM__ for the form root.' },
        properties: { type: 'object', description: 'Property name/value pairs to set (strings, finite numbers, or booleans).' },
      },
    },
  },
  {
    name: 'vba_sync_vbe',
    description: 'Inspect or trigger VBE synchronization: action `status` (default) returns connection, mappings and conflicts; `syncNow`, `pullAll` and `pushAll` trigger synchronization when a VBE sync service is configured.',
    inputSchema: {
      type: 'object',
      additionalProperties: false,
      properties: {
        action: { type: 'string', enum: ['status', 'syncNow', 'pullAll', 'pushAll'], description: 'Sync action (default status).' },
        project: { type: 'string', description: 'Optional project name filter.' },
        component: { type: 'string', description: 'Optional component name for syncNow.' },
      },
    },
  },
];

export interface McpProjectModule {
  name: string;
  kind: VbeComponentKind;
  uri: string;
  relativePath: string;
  sheetName?: string;
  lineCount?: number;
}

export interface McpProjectTree {
  name: string;
  root: string;
  errors: string[];
  modules: McpProjectModule[];
  config?: Record<string, unknown>;
}

export interface McpProjectTreeResult {
  projects: McpProjectTree[];
}

export interface McpDiagnosticItem {
  uri: string;
  project?: string;
  module?: string;
  line: number;
  character: number;
  endLine: number;
  endCharacter: number;
  severity: 'error' | 'warning' | 'information' | 'hint';
  code?: string | number;
  source?: string;
  message: string;
}

export interface McpDiagnosticsResult {
  diagnostics: McpDiagnosticItem[];
  total: number;
  truncated: boolean;
}

export interface McpSymbolItem {
  name: string;
  kind: string;
  kindNumber?: number;
  uri: string;
  project?: string;
  containerName?: string;
  line: number;
  character: number;
}

export interface McpSymbolSearchResult {
  query: string;
  symbols: McpSymbolItem[];
  total: number;
  truncated: boolean;
}

export interface McpReferenceItem {
  uri: string;
  project?: string;
  module?: string;
  line: number;
  character: number;
  endLine?: number;
  endCharacter?: number;
  isDeclaration?: boolean;
}

export interface McpReferencesResult {
  symbol?: { name: string; kind: string; uri?: string };
  references: McpReferenceItem[];
  total: number;
}

export interface McpModuleReadResult {
  project?: string;
  name: string;
  kind: VbeComponentKind;
  uri: string;
  relativePath?: string;
  code: string;
  lineCount?: number;
}

export interface McpModuleWriteResult {
  project?: string;
  name?: string;
  uri: string;
  codeHash: string;
  bytes?: number;
  changed?: boolean;
}

export interface McpModuleFormatResult {
  project?: string;
  module: string;
  uri: string;
  code: string;
  changed: boolean;
  written?: boolean;
}

export interface McpFormDesignResult {
  project?: string;
  module: string;
  kind?: VbeComponentKind;
  uri: string;
  design: FormDesign;
  inferred?: boolean;
}

export interface McpToolBackend {
  getProjectTree(project?: string): Promise<McpProjectTreeResult>;
  readModule(args: { project?: string; module: string }): Promise<McpModuleReadResult>;
  writeModule(args: { project?: string; module: string; code: string }): Promise<McpModuleWriteResult>;
  formatModule(args: { project?: string; module: string; options?: Record<string, unknown>; write?: boolean }): Promise<McpModuleFormatResult>;
  getDiagnostics(args: { project?: string; module?: string }): Promise<McpDiagnosticsResult>;
  searchSymbols(args: { query: string; project?: string; limit?: number }): Promise<McpSymbolSearchResult>;
  findReferences(args: { uri: string; line: number; character: number; includeDeclaration?: boolean }): Promise<McpReferencesResult>;
  runMacro(args: { project: string; component: string; procedure: string; args?: unknown[] }): Promise<unknown>;
  evaluateImmediate(args: { project: string; expression: string }): Promise<unknown>;
  getFormDesign(args: { project?: string; module: string }): Promise<McpFormDesignResult>;
  updateFormControl(args: { project?: string; module: string; controlName: string; properties: Record<string, unknown> }): Promise<unknown>;
  syncVbe(args: { action?: string; project?: string; component?: string }): Promise<unknown>;
  listResources?(): Promise<McpResourceItem[]> | McpResourceItem[];
  readResource?(uri: string): Promise<McpResourceContent | undefined> | McpResourceContent | undefined;
}

export interface McpResourceItem {
  uri: string;
  name: string;
  description?: string;
  mimeType?: string;
}

export interface McpResourceContent {
  uri: string;
  mimeType: string;
  text: string;
}

export interface McpRouterOptions {
  guard?: () => void;
  serverInfo?: { name: string; version: string };
  protocolVersion?: string;
}

interface JsonSchemaProperty {
  type?: string;
  enum?: readonly unknown[];
  description?: string;
}

interface JsonSchemaObject {
  type?: string;
  properties?: Record<string, JsonSchemaProperty>;
  required?: string[];
  additionalProperties?: boolean;
}

function asRecord(value: unknown): Record<string, unknown> | undefined {
  return value !== null && typeof value === 'object' && !Array.isArray(value)
    ? value as Record<string, unknown>
    : undefined;
}

function errorMessage(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}

function isJsonRpcId(value: unknown): value is JsonRpcId {
  return typeof value === 'string' || typeof value === 'number' || value === null;
}

function failure(id: JsonRpcId, code: number, message: string, data?: unknown): JsonRpcFailure {
  return { jsonrpc: '2.0', id, error: data === undefined ? { code, message } : { code, message, data } };
}

function valueToText(value: unknown): string {
  if (typeof value === 'string') { return value; }
  try { return JSON.stringify(value, null, 2) ?? String(value); } catch { return String(value); }
}

function toolSuccess(value: unknown): Record<string, unknown> {
  const result: Record<string, unknown> = {
    content: [{ type: 'text', text: valueToText(value) }],
    isError: false,
  };
  if (value !== null && typeof value === 'object' && !Array.isArray(value)) { result.structuredContent = value; }
  return result;
}

function toolFailure(error: unknown): Record<string, unknown> {
  const message = errorMessage(error);
  return {
    content: [{ type: 'text', text: `Error: ${message}` }],
    isError: true,
  };
}

function validateToolArguments(tool: McpToolDefinition, args: Record<string, unknown>): void {
  const schema = tool.inputSchema as JsonSchemaObject;
  const properties = schema.properties ?? {};
  for (const required of schema.required ?? []) {
    if (!(required in args) || args[required] === undefined) {
      throw new JsonRpcError(JsonRpcErrorCode.InvalidParams, `缺少必填参数：${required}。`);
    }
  }
  if (schema.additionalProperties === false) {
    for (const key of Object.keys(args)) {
      if (!(key in properties)) {
        throw new JsonRpcError(JsonRpcErrorCode.InvalidParams, `未知参数：${key}。`);
      }
    }
  }
  for (const [key, value] of Object.entries(args)) {
    if (value === undefined) { continue; }
    const definition = properties[key];
    if (!definition) { continue; }
    if (definition.type === 'string' && typeof value !== 'string') {
      throw new JsonRpcError(JsonRpcErrorCode.InvalidParams, `参数 ${key} 必须为字符串。`);
    }
    if ((definition.type === 'number' || definition.type === 'integer') && (typeof value !== 'number' || !Number.isFinite(value))) {
      throw new JsonRpcError(JsonRpcErrorCode.InvalidParams, `参数 ${key} 必须为有限数字。`);
    }
    if (definition.type === 'integer' && typeof value === 'number' && !Number.isInteger(value)) {
      throw new JsonRpcError(JsonRpcErrorCode.InvalidParams, `参数 ${key} 必须为整数。`);
    }
    if (definition.type === 'boolean' && typeof value !== 'boolean') {
      throw new JsonRpcError(JsonRpcErrorCode.InvalidParams, `参数 ${key} 必须为布尔值。`);
    }
    if (definition.type === 'array' && !Array.isArray(value)) {
      throw new JsonRpcError(JsonRpcErrorCode.InvalidParams, `参数 ${key} 必须为数组。`);
    }
    if (definition.type === 'object' && !asRecord(value)) {
      throw new JsonRpcError(JsonRpcErrorCode.InvalidParams, `参数 ${key} 必须为对象。`);
    }
    if (definition.enum && !definition.enum.includes(value)) {
      throw new JsonRpcError(JsonRpcErrorCode.InvalidParams, `参数 ${key} 取值无效。`);
    }
  }
}

export function moduleResourceUri(project: string, module: string): string {
  return `vba://module/${encodeURIComponent(project)}/${encodeURIComponent(module)}`;
}

function parseModuleResourceUri(uri: string): { project: string; module: string } | undefined {
  const prefix = 'vba://module/';
  if (!uri.startsWith(prefix)) { return undefined; }
  const rest = uri.slice(prefix.length);
  const slash = rest.indexOf('/');
  if (slash <= 0 || slash === rest.length - 1) { return undefined; }
  try {
    const project = decodeURIComponent(rest.slice(0, slash));
    const module = decodeURIComponent(rest.slice(slash + 1));
    if (!project || !module || module.includes('/')) { return undefined; }
    return { project, module };
  } catch { return undefined; }
}

export class McpRouter {
  private readonly serverInfo: { name: string; version: string };
  private readonly protocolVersion: string;
  private readonly guard?: () => void;

  constructor(readonly backend: McpToolBackend, options: McpRouterOptions = {}) {
    this.serverInfo = options.serverInfo ?? { name: MCP_SERVER_NAME, version: MCP_SERVER_VERSION };
    this.protocolVersion = options.protocolVersion ?? MCP_PROTOCOL_VERSION;
    this.guard = options.guard;
  }

  async handle(raw: unknown): Promise<JsonRpcResponse | JsonRpcResponse[] | null> {
    if (Array.isArray(raw)) {
      if (raw.length === 0) { return failure(null, JsonRpcErrorCode.InvalidRequest, 'Invalid Request'); }
      const responses: JsonRpcResponse[] = [];
      for (const item of raw) {
        const response = await this.handleSingle(item);
        if (response) { responses.push(response); }
      }
      return responses.length ? responses : null;
    }
    return this.handleSingle(raw);
  }

  private async handleSingle(raw: unknown): Promise<JsonRpcResponse | null> {
    const record = asRecord(raw);
    if (!record) { return failure(null, JsonRpcErrorCode.InvalidRequest, 'Invalid Request'); }
    const hasId = Object.prototype.hasOwnProperty.call(record, 'id');
    if (hasId && !isJsonRpcId(record.id)) {
      return failure(null, JsonRpcErrorCode.InvalidRequest, 'Invalid Request');
    }
    if (record.jsonrpc !== '2.0' || typeof record.method !== 'string') {
      return failure(hasId ? record.id as JsonRpcId : null, JsonRpcErrorCode.InvalidRequest, 'Invalid Request');
    }
    // JSON-RPC 通知没有 id，不返回任何响应。
    if (!hasId) { return null; }
    const id = record.id as JsonRpcId;
    try {
      const result = await this.dispatch(record.method, record.params);
      return { jsonrpc: '2.0', id, result };
    } catch (error) {
      if (error instanceof JsonRpcError) { return failure(id, error.code, error.message, error.data); }
      return failure(id, JsonRpcErrorCode.InternalError, errorMessage(error));
    }
  }

  private async dispatch(method: string, rawParams: unknown): Promise<unknown> {
    switch (method) {
      case 'initialize': {
        const params = asRecord(rawParams);
        const requested = typeof params?.protocolVersion === 'string' ? params.protocolVersion : undefined;
        return {
          protocolVersion: requested ?? this.protocolVersion,
          capabilities: {
            tools: { listChanged: false },
            resources: { subscribe: false, listChanged: false },
            logging: {},
          },
          serverInfo: this.serverInfo,
        };
      }
      case 'notifications/initialized':
      case 'initialized':
      case 'notifications/cancelled':
      case 'notifications/roots/list_changed':
      case 'logging/setLevel':
        return {};
      case 'ping':
        return {};
      case 'tools/list':
        return { tools: MCP_TOOLS };
      case 'tools/call':
        return await this.handleToolsCall(rawParams);
      case 'resources/list':
        this.guard?.();
        return { resources: await this.listResources() };
      case 'resources/templates/list':
        return {
          resourceTemplates: [{
            uriTemplate: MCP_MODULE_RESOURCE_TEMPLATE,
            name: 'VBA module source',
            description: 'UTF-8 source text of a module in a project; project and name are URI-encoded.',
            mimeType: 'text/plain',
          }],
        };
      case 'resources/read':
        this.guard?.();
        return await this.handleResourceRead(rawParams);
      default:
        throw new JsonRpcError(JsonRpcErrorCode.MethodNotFound, `Method not found: ${method}`);
    }
  }

  private async handleToolsCall(rawParams: unknown): Promise<unknown> {
    const params = asRecord(rawParams);
    if (!params || typeof params.name !== 'string') {
      throw new JsonRpcError(JsonRpcErrorCode.InvalidParams, 'tools/call 需要字符串参数 name。');
    }
    const tool = MCP_TOOLS.find(item => item.name === params.name);
    if (!tool) {
      throw new JsonRpcError(JsonRpcErrorCode.InvalidParams, `未知工具：${params.name}。`);
    }
    const args = params.arguments === undefined ? {} : asRecord(params.arguments);
    if (!args) {
      throw new JsonRpcError(JsonRpcErrorCode.InvalidParams, 'tools/call 的 arguments 必须为对象。');
    }
    validateToolArguments(tool, args);
    try {
      this.guard?.();
    } catch (error) {
      return toolFailure(error);
    }
    try {
      const value = await this.callTool(tool.name, args);
      return toolSuccess(value);
    } catch (error) {
      return toolFailure(error);
    }
  }

  private async callTool(name: string, args: Record<string, unknown>): Promise<unknown> {
    const str = (key: string): string => args[key] as string;
    const optStr = (key: string): string | undefined => typeof args[key] === 'string' ? args[key] as string : undefined;
    switch (name) {
      case 'vba_get_project_tree':
        return this.backend.getProjectTree(optStr('project'));
      case 'vba_read_module':
        return this.backend.readModule({ project: optStr('project'), module: str('module') });
      case 'vba_write_module':
        return this.backend.writeModule({ project: optStr('project'), module: str('module'), code: str('code') });
      case 'vba_format_module':
        return this.backend.formatModule({
          project: optStr('project'),
          module: str('module'),
          options: asRecord(args.options),
          write: typeof args.write === 'boolean' ? args.write : undefined,
        });
      case 'vba_get_diagnostics':
        return this.backend.getDiagnostics({ project: optStr('project'), module: optStr('module') });
      case 'vba_search_symbols':
        return this.backend.searchSymbols({
          query: str('query'),
          project: optStr('project'),
          limit: typeof args.limit === 'number' ? args.limit : undefined,
        });
      case 'vba_find_references':
        return this.backend.findReferences({
          uri: str('uri'),
          line: args.line as number,
          character: args.character as number,
          includeDeclaration: typeof args.includeDeclaration === 'boolean' ? args.includeDeclaration : undefined,
        });
      case 'vba_run_macro':
        return this.backend.runMacro({
          project: str('project'),
          component: str('component'),
          procedure: str('procedure'),
          args: Array.isArray(args.args) ? args.args : undefined,
        });
      case 'vba_evaluate_immediate':
        return this.backend.evaluateImmediate({ project: str('project'), expression: str('expression') });
      case 'vba_get_form_design':
        return this.backend.getFormDesign({ project: optStr('project'), module: str('module') });
      case 'vba_update_form_control':
        return this.backend.updateFormControl({
          project: optStr('project'),
          module: str('module'),
          controlName: str('controlName'),
          properties: args.properties as Record<string, unknown>,
        });
      case 'vba_sync_vbe':
        return this.backend.syncVbe({
          action: optStr('action') ?? 'status',
          project: optStr('project'),
          component: optStr('component'),
        });
      default:
        throw new JsonRpcError(JsonRpcErrorCode.InvalidParams, `未知工具：${name}。`);
    }
  }

  private async listResources(): Promise<McpResourceItem[]> {
    const resources: McpResourceItem[] = [{
      uri: 'vba://projects',
      name: 'VBAdminx projects',
      description: 'VBA projects and modules tree (JSON).',
      mimeType: 'application/json',
    }];
    try {
      if (this.backend.listResources) {
        resources.push(...await this.backend.listResources());
      } else {
        const tree = await this.backend.getProjectTree();
        const seen = new Set(resources.map(item => item.uri));
        for (const project of tree.projects ?? []) {
          for (const module of project.modules ?? []) {
            const uri = moduleResourceUri(project.name, module.name);
            if (seen.has(uri)) { continue; }
            seen.add(uri);
            resources.push({
              uri,
              name: `${project.name}/${module.name}`,
              description: `${module.kind} module (${module.relativePath})`,
              mimeType: 'text/plain',
            });
          }
        }
      }
    } catch { /* 资源列表始终包含工程树入口；工程扫描失败时不阻塞列表。 */ }
    return resources;
  }

  private async handleResourceRead(rawParams: unknown): Promise<unknown> {
    const params = asRecord(rawParams);
    if (!params || typeof params.uri !== 'string') {
      throw new JsonRpcError(JsonRpcErrorCode.InvalidParams, 'resources/read 需要字符串参数 uri。');
    }
    const uri = params.uri;
    if (uri === 'vba://projects') {
      const tree = await this.backend.getProjectTree();
      return { contents: [{ uri, mimeType: 'application/json', text: JSON.stringify(tree, null, 2) }] };
    }
    if (this.backend.readResource) {
      const custom = await this.backend.readResource(uri);
      if (custom) { return { contents: [custom] }; }
    }
    const moduleRef = parseModuleResourceUri(uri);
    if (moduleRef) {
      const module = await this.backend.readModule(moduleRef);
      return { contents: [{ uri, mimeType: 'text/plain', text: module.code }] };
    }
    throw new JsonRpcError(JsonRpcErrorCode.InvalidParams, `未知资源：${uri}。`);
  }
}

/* -------------------------------------------------------------------------- */
/* 窗体设计段离线更新（不依赖 vscode，供独立 MCP 与扩展桥共用）                */
/* -------------------------------------------------------------------------- */

export interface FormControlUpdateResult {
  code: string;
  changedProperties: string[];
  addedProperties: string[];
  design: FormDesign;
}

const FORM_CONTROL_PROPERTY_NAME = /^[A-Za-z_][A-Za-z0-9_.]*$/;
const RESERVED_FORM_CONTROL_PROPERTY_NAMES = new Set([
  'begin', 'end', 'beginproperty', 'endproperty', 'attribute', 'version',
]);
const FORM_CONTROL_CONTROL_CHARS = /[\r\n\0]/;

/** 校验窗体控件属性名/值，拒绝结构关键字、非法标识符以及换行/空字符注入。 */
export function validateControlInFormProperties(properties: Record<string, unknown>): void {
  for (const [key, value] of Object.entries(properties)) {
    if (FORM_CONTROL_CONTROL_CHARS.test(key)
      || !FORM_CONTROL_PROPERTY_NAME.test(key)
      || RESERVED_FORM_CONTROL_PROPERTY_NAMES.has(key.toLowerCase())) {
      throw new Error(`控件属性名无效：${JSON.stringify(key)}。`);
    }
    if (value === undefined) { continue; }
    if (typeof value === 'string' && FORM_CONTROL_CONTROL_CHARS.test(value)) {
      throw new Error(`控件属性 ${key} 的值不能包含换行或空字符。`);
    }
    if (typeof value !== 'string' && typeof value !== 'number' && typeof value !== 'boolean') {
      throw new Error('控件属性值只支持字符串、有限数字或布尔值。');
    }
    if (typeof value === 'number' && !Number.isFinite(value)) {
      throw new Error('控件属性数值必须为有限数字。');
    }
  }
}

function formatFormControlValue(value: unknown): string {
  if (typeof value === 'string') {
    if (FORM_CONTROL_CONTROL_CHARS.test(value)) {
      throw new Error('控件属性值不能包含换行或空字符。');
    }
    return `"${value.replaceAll('"', '""')}"`;
  }
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) { throw new Error('控件属性数值必须为有限数字。'); }
    return String(value);
  }
  if (typeof value === 'boolean') { return value ? 'True' : 'False'; }
  throw new Error('控件属性值只支持字符串、有限数字或布尔值。');
}

/**
 * 在 .frm 文本的设计段中查找指定控件（`__FORM__` 表示根窗体），更新已有属性或补入缺失属性。
 * 只修改目标控件的直接属性，不触碰嵌套控件或其他文本。
 */
export function updateControlInFormText(
  source: string,
  controlName: string,
  properties: Record<string, unknown>,
): FormControlUpdateResult {
  if (!controlName || !controlName.trim()) { throw new Error('必须指定控件名称（窗体本身使用 __FORM__）。'); }
  if (FORM_CONTROL_CONTROL_CHARS.test(controlName)) { throw new Error('控件名称不能包含换行或空字符。'); }
  validateControlInFormProperties(properties);
  const eol = source.includes('\r\n') ? '\r\n' : '\n';
  const lines = source.split(/\r?\n/);
  interface BeginBlock { line: number; name: string; }
  const stack: BeginBlock[] = [];
  let target: { start: number; end: number } | undefined;
  const wanted = controlName.trim().toLowerCase();

  for (let index = 0; index < lines.length; index++) {
    const line = lines[index]!;
    if (/^\s*BeginProperty\b/i.test(line) || /^\s*EndProperty\s*$/i.test(line)) { continue; }
    const begin = /^\s*Begin\s+(.+?)\s*$/i.exec(line);
    if (begin && !/^\s*BeginProperty\b/i.test(line)) {
      const tokens = begin[1]!.trim().split(/\s+/);
      const name = tokens[tokens.length - 1] ?? '';
      const isRoot = stack.length === 0;
      stack.push({ line: index, name });
      if (!target && (wanted === '__form__' ? isRoot : name.toLowerCase() === wanted)) {
        target = { start: index, end: -1 };
      }
      continue;
    }
    if (/^\s*End\s*$/i.test(line)) {
      const block = stack.pop();
      if (target && block && block.line === target.start && target.end < 0) { target.end = index; }
    }
  }
  if (!target || target.end < 0) {
    throw new Error(`未找到窗体设计段中的控件：${controlName}。`);
  }

  const pending = new Map<string, { key: string; value: unknown }>();
  for (const [key, value] of Object.entries(properties)) {
    if (value === undefined) { continue; }
    pending.set(key.toLowerCase(), { key, value });
  }
  const changedProperties: string[] = [];
  const addedProperties: string[] = [];
  const startIndent = /^\s*/.exec(lines[target.start]!)?.[0] ?? '';
  let propertyIndent = `${startIndent}    `;
  let insertAt = target.end;
  let nestedLevel = 0;
  let propertyLevel = 0;

  for (let index = target.start + 1; index < target.end; index++) {
    const line = lines[index]!;
    if (/^\s*BeginProperty\b/i.test(line)) { propertyLevel++; continue; }
    if (/^\s*EndProperty\s*$/i.test(line)) { if (propertyLevel > 0) { propertyLevel--; } continue; }
    if (propertyLevel > 0) { continue; }
    if (/^\s*Begin\s+/i.test(line)) {
      if (nestedLevel === 0 && insertAt === target.end) { insertAt = index; }
      nestedLevel++;
      continue;
    }
    if (/^\s*End\s*$/i.test(line)) {
      if (nestedLevel > 0) { nestedLevel--; }
      continue;
    }
    if (nestedLevel > 0) { continue; }
    const match = /^(\s*)([A-Za-z][A-Za-z0-9_]*)(\s*=\s*)(.*)$/.exec(line);
    if (!match) { continue; }
    const leading = match[1]!;
    const key = match[2]!;
    const separator = match[3]!;
    if (leading.length > startIndent.length) { propertyIndent = leading; }
    const entry = pending.get(key.toLowerCase());
    if (!entry) { continue; }
    const nextLine = `${leading}${key}${separator}${formatFormControlValue(entry.value)}`;
    if (nextLine !== line) {
      lines[index] = nextLine;
      changedProperties.push(entry.key);
    }
    pending.delete(key.toLowerCase());
  }

  if (pending.size) {
    const additions: string[] = [];
    for (const entry of pending.values()) {
      additions.push(`${propertyIndent}${entry.key} = ${formatFormControlValue(entry.value)}`);
      addedProperties.push(entry.key);
    }
    lines.splice(insertAt, 0, ...additions);
  }

  const code = lines.join(eol);
  return { code, changedProperties, addedProperties, design: parseFormDesign(code) };
}

/* -------------------------------------------------------------------------- */
/* VS Code 扩展宿主后端（所有 vscode 访问都在调用时按需 require）              */
/* -------------------------------------------------------------------------- */

type VscodeModule = typeof import('vscode');
let cachedVscode: VscodeModule | undefined | null = null;

function loadVscode(): VscodeModule {
  if (cachedVscode) { return cachedVscode; }
  try {
    cachedVscode = require('vscode') as VscodeModule;
    return cachedVscode;
  } catch {
    cachedVscode = undefined;
    throw new Error('VS Code API 不可用（该操作只能在扩展宿主中运行）。');
  }
}

function tryLoadVscode(): VscodeModule | undefined {
  try { return loadVscode(); } catch { return undefined; }
}

export interface ExtensionMcpBackendOptions {
  api?: Pick<VbadminxApi, 'vbe' | 'sync' | 'forms' | 'language'> & Partial<Pick<VbadminxApi, 'debug' | 'mcp'>>;
  client?: LanguageClient;
  vbe?: VbeBridgeTransport;
  sync?: VbeSyncProvider;
}

interface ScannedModule {
  name: string;
  kind: VbeComponentKind;
  uri: string;
  relativePath: string;
  path: string;
  project: string;
  projectRoot: string;
}

interface ScannedProject {
  name: string;
  root: string;
  errors: string[];
  config?: Record<string, unknown>;
  modules: ScannedModule[];
}

const IGNORED_SEGMENTS = new Set(['node_modules', '.git', '.svn', '.vscode-test', 'dist', 'output']);
const WORKSPACE_EXCLUDE = '**/{node_modules,.git,.svn,.vscode-test,dist,output}/**';

const SYMBOL_KINDS: Record<number, string> = {
  1: 'file', 2: 'module', 3: 'namespace', 4: 'package', 5: 'class', 6: 'method',
  7: 'property', 8: 'field', 9: 'constructor', 10: 'enum', 11: 'interface', 12: 'function',
  13: 'variable', 14: 'constant', 15: 'string', 16: 'number', 17: 'boolean', 18: 'array',
  19: 'object', 20: 'key', 21: 'null', 22: 'enumMember', 23: 'struct', 24: 'event',
  25: 'operator', 26: 'typeParameter',
};

export function symbolKindName(kind: number): string {
  return SYMBOL_KINDS[kind] ?? `kind${kind}`;
}

function normalizeForCompare(value: string): string {
  return process.platform === 'win32' ? value.toLowerCase() : value;
}

function isSubPath(root: string, target: string): boolean {
  const relative = path.relative(normalizeForCompare(root), normalizeForCompare(target));
  return relative === '' || (!relative.startsWith('..') && !path.isAbsolute(relative));
}

function hasIgnoredSegment(value: string): boolean {
  return value.split(/[\\/]/).some(segment => IGNORED_SEGMENTS.has(segment));
}

function moduleKindFromExtension(fsPath: string): VbeComponentKind {
  const extension = path.extname(fsPath).toLowerCase();
  if (extension === '.frm') { return 'form'; }
  if (extension === '.cls') { return 'class'; }
  return 'standard';
}

function isComponentKind(value: unknown): value is VbeComponentKind {
  return value === 'standard' || value === 'class' || value === 'document' || value === 'form';
}

function findScannedProject(projects: ScannedProject[], query: string): ScannedProject | undefined {
  const wanted = query.trim().toLowerCase();
  if (!wanted) { return undefined; }
  return projects.find(project =>
    project.name.toLowerCase() === wanted
    || normalizeForCompare(project.root).toLowerCase() === normalizeForCompare(query).toLowerCase()
    || path.basename(project.root).toLowerCase() === wanted);
}

async function scanExtensionWorkspace(vs: VscodeModule): Promise<ScannedProject[]> {
  const projects: ScannedProject[] = [];
  const configUris = await vs.workspace.findFiles('**/vba-project.json', WORKSPACE_EXCLUDE, 2000);
  for (const uri of configUris) {
    if (!vs.workspace.getWorkspaceFolder(uri)) { continue; }
    const root = path.dirname(uri.fsPath);
    if (hasIgnoredSegment(root)) { continue; }
    const errors: string[] = [];
    let config: Record<string, unknown> | undefined;
    try {
      const bytes = await vs.workspace.fs.readFile(uri);
      const parsed: unknown = JSON.parse(Buffer.from(bytes).toString('utf8'));
      const record = asRecord(parsed);
      if (!record) { throw new Error('工程配置必须为 JSON 对象。'); }
      config = record;
    } catch (error) {
      errors.push(`无法读取 vba-project.json：${errorMessage(error)}`);
    }
    const rawName = config?.name;
    const name = typeof rawName === 'string' && rawName.trim() ? rawName.trim() : path.basename(root);
    projects.push({ name, root, errors, config, modules: [] });
  }
  for (const folder of vs.workspace.workspaceFolders ?? []) {
    const root = folder.uri.fsPath;
    if (hasIgnoredSegment(root)) { continue; }
    if (!projects.some(project => normalizeForCompare(project.root) === normalizeForCompare(root))) {
      projects.push({ name: folder.name || path.basename(root), root, errors: [], modules: [] });
    }
  }
  const moduleUris = await vs.workspace.findFiles('**/*.{bas,cls,frm}', WORKSPACE_EXCLUDE, 10000);
  for (const uri of moduleUris) {
    const fsPath = uri.fsPath;
    if (!vs.workspace.getWorkspaceFolder(uri)) { continue; }
    let owner: ScannedProject | undefined;
    for (const project of projects) {
      if (!isSubPath(project.root, fsPath)) { continue; }
      if (!owner || project.root.length > owner.root.length) { owner = project; }
    }
    if (!owner) { continue; }
    const relativePath = path.relative(owner.root, fsPath).replaceAll('\\', '/');
    const modulesConfig = asRecord(owner.config?.modules);
    const mapping = asRecord(modulesConfig?.[relativePath]);
    const nameOverride = typeof mapping?.name === 'string' && mapping.name.trim() ? mapping.name.trim() : undefined;
    const kindOverride = isComponentKind(mapping?.kind) ? mapping.kind : undefined;
    const kind = kindOverride ?? moduleKindFromExtension(fsPath);
    const extension = path.extname(fsPath);
    const name = nameOverride ?? path.basename(fsPath, extension);
    owner.modules.push({
      name,
      kind,
      uri: uri.toString(),
      relativePath,
      path: fsPath,
      project: owner.name,
      projectRoot: owner.root,
    });
  }
  for (const project of projects) { project.modules.sort((a, b) => a.relativePath.localeCompare(b.relativePath)); }
  return projects;
}

function resolveScannedModule(
  projects: ScannedProject[],
  args: { project?: string; module: string },
): { project: ScannedProject; module: ScannedModule } {
  let candidatesProjects = projects;
  if (args.project !== undefined && args.project.trim() !== '') {
    const filter = args.project;
    candidatesProjects = projects.filter(project =>
      project.name.toLowerCase() === filter.trim().toLowerCase()
      || normalizeForCompare(project.root).toLowerCase() === normalizeForCompare(filter.trim()).toLowerCase()
      || path.basename(project.root).toLowerCase() === filter.trim().toLowerCase());
    if (!candidatesProjects.length) { throw new Error(`找不到工程：${args.project}。`); }
  }
  const target = args.module.replaceAll('\\', '/');
  const targetLower = target.toLowerCase();
  const hasPathSeparator = /[\\/]/.test(args.module);
  const absoluteTarget = hasPathSeparator || path.isAbsolute(args.module) ? normalizeForCompare(path.resolve(args.module)) : undefined;
  const candidates: Array<{ project: ScannedProject; module: ScannedModule }> = [];
  for (const project of candidatesProjects) {
    for (const module of project.modules) {
      const candidatePath = normalizeForCompare(module.path);
      const candidateRelative = module.relativePath.toLowerCase();
      const candidateBase = path.posix.basename(module.relativePath).toLowerCase();
      const candidateStem = path.basename(module.path, path.extname(module.path)).toLowerCase();
      if (module.uri === args.module
        || targetLower === `vba://module/${encodeURIComponent(project.name).toLowerCase()}/${encodeURIComponent(module.name).toLowerCase()}`
        || candidateRelative === targetLower
        || candidateBase === targetLower
        || module.name.toLowerCase() === targetLower
        || candidateStem === targetLower
        || (absoluteTarget !== undefined && candidatePath === absoluteTarget)) {
        candidates.push({ project, module });
      }
    }
  }
  const unique = [...new Map(candidates.map(item => [item.module.uri, item])).values()];
  if (!unique.length) { throw new Error(`找不到模块：${args.module}。`); }
  if (unique.length > 1) {
    throw new Error(`模块 ${args.module} 不唯一：${unique.map(item => `${item.project.name}/${item.module.relativePath}`).join(', ')}。请指定 project。`);
  }
  return unique[0]!;
}

async function resolveExtensionModule(
  vs: VscodeModule,
  args: { project?: string; module: string },
): Promise<{ project: ScannedProject; module: ScannedModule; projects: ScannedProject[] }> {
  const projects = await scanExtensionWorkspace(vs);
  const found = resolveScannedModule(projects, args);
  return { ...found, projects };
}

function projectOfModule(projects: ScannedProject[], moduleUri: string): ScannedProject | undefined {
  for (const project of projects) {
    if (project.modules.some(module => module.uri === moduleUri)) { return project; }
  }
  return undefined;
}

function moduleOfUri(projects: ScannedProject[], moduleUri: string): ScannedModule | undefined {
  for (const project of projects) {
    const found = project.modules.find(module => module.uri === moduleUri);
    if (found) { return found; }
  }
  return undefined;
}

function severityFromVscode(severity: number): McpDiagnosticItem['severity'] {
  if (severity === 0) { return 'error'; }
  if (severity === 1) { return 'warning'; }
  if (severity === 2) { return 'information'; }
  return 'hint';
}

function diagnosticCodeOf(code: unknown): string | number | undefined {
  if (typeof code === 'string' || typeof code === 'number') { return code; }
  if (code && typeof code === 'object' && 'value' in code) {
    const value = (code as { value?: unknown }).value;
    if (typeof value === 'string' || typeof value === 'number') { return value; }
  }
  return undefined;
}

function toFormatOptions(raw: Record<string, unknown> | undefined): FormatOptions {
  const options: FormatOptions = {};
  if (!raw) { return options; }
  if (typeof raw.tabSize === 'number' && Number.isFinite(raw.tabSize)) { options.tabSize = raw.tabSize; }
  if (typeof raw.insertSpaces === 'boolean') { options.insertSpaces = raw.insertSpaces; }
  if (typeof raw.keywordCase === 'boolean') { options.keywordCase = raw.keywordCase; }
  if (typeof raw.lineWrap === 'boolean') { options.lineWrap = raw.lineWrap; }
  if (typeof raw.reorderDeclarations === 'boolean') { options.reorderDeclarations = raw.reorderDeclarations; }
  if (typeof raw.formatDesign === 'boolean') { options.formatDesign = raw.formatDesign; }
  return options;
}

async function readExtensionModuleDocument(
  vs: VscodeModule,
  uri: string,
): Promise<{ document: vscode.TextDocument; text: string }> {
  const document = await vs.workspace.openTextDocument(vs.Uri.parse(uri));
  return { document, text: document.getText() };
}

async function writeExtensionModuleDocument(vs: VscodeModule, document: vscode.TextDocument, text: string): Promise<boolean> {
  const before = document.getText();
  if (before === text) { return false; }
  const edit = new vs.WorkspaceEdit();
  edit.replace(document.uri, new vs.Range(document.positionAt(0), document.positionAt(before.length)), text);
  if (!await vs.workspace.applyEdit(edit)) { throw new Error(`VS Code 拒绝应用模块修改：${document.uri.toString()}。`); }
  if (document.isDirty) {
    if (!await document.save()) { throw new Error(`保存模块失败：${document.uri.toString()}。`); }
  }
  return true;
}

function vbeTransportFor(options: ExtensionMcpBackendOptions): VbeBridgeTransport | undefined {
  return options.vbe;
}

function requireVbeCall<T>(options: ExtensionMcpBackendOptions, action: (transport: VbeBridgeTransport) => Promise<T>, apiAction?: (api: NonNullable<ExtensionMcpBackendOptions['api']>) => Promise<T>): Promise<T> {
  if (options.api && apiAction) { return apiAction(options.api); }
  const transport = vbeTransportFor(options);
  if (transport) { return action(transport); }
  throw new Error('VBE 连接未配置或尚未建立。');
}

type VbeCodeClient = Pick<VbadminxApi['vbe'], 'getComponentCode' | 'setComponentCode'>;

interface VbeTarget {
  project: string;
  component: string;
  kind: VbeComponentKind;
  uri: string;
  componentInfo?: VbeComponentInfo;
}

function isVbeUriText(value: string): boolean {
  return /^vbe:/i.test(value.trim());
}

function vbeComponentFileName(name: string, kind: VbeComponentKind): string {
  return `${name}${kindToExtension(kind)}`;
}

function kindFromVbeUriExtension(extension: string): VbeComponentKind {
  const ext = extension.toLowerCase();
  if (ext === '.frm') { return 'form'; }
  if (ext === '.cls') { return 'class'; }
  return 'standard';
}

function vbeBaseName(fileName: string): string {
  const normalized = fileName.replaceAll('\\', '/');
  return normalized.slice(normalized.lastIndexOf('/') + 1);
}

function projectMatchesQuery(name: string, fileName: string, query?: string): boolean {
  if (query === undefined || query.trim() === '') { return true; }
  const wanted = query.trim().toLowerCase();
  const base = vbeBaseName(fileName).toLowerCase();
  const stem = base.replace(/\.[^.]+$/, '');
  return name.toLowerCase() === wanted
    || fileName.toLowerCase() === wanted
    || base === wanted
    || stem === wanted;
}

async function listLiveVbeProjects(options: ExtensionMcpBackendOptions): Promise<VbeProjectInfo[] | undefined> {
  const apiVbe = options.api?.vbe;
  if (apiVbe) {
    try {
      const status = apiVbe.getStatus();
      if (status.connected) {
        if (status.projects.length) { return [...status.projects]; }
        try { return await apiVbe.listProjects(); } catch { return []; }
      }
    } catch { /* 回退到显式 transport */ }
  }
  const transport = vbeTransportFor(options);
  if (!transport) { return undefined; }
  try { return await transport.listProjects(); } catch { return undefined; }
}

function vbeCodeClientFor(options: ExtensionMcpBackendOptions): VbeCodeClient | undefined {
  const apiVbe = options.api?.vbe;
  if (apiVbe) { return apiVbe; }
  const transport = vbeTransportFor(options);
  return transport ? transport : undefined;
}

function findLiveVbeComponent(
  projects: VbeProjectInfo[],
  args: { project?: string; module: string },
): { project: VbeProjectInfo; component: VbeComponentInfo } | undefined {
  const filtered = projects.filter(project => projectMatchesQuery(project.name, project.fileName ?? '', args.project));
  if (!filtered.length) { return undefined; }
  const target = args.module.trim().replaceAll('\\', '/').toLowerCase();
  const base = target.slice(target.lastIndexOf('/') + 1);
  const matches: Array<{ project: VbeProjectInfo; component: VbeComponentInfo }> = [];
  for (const project of filtered) {
    for (const component of project.components ?? []) {
      const fileName = vbeComponentFileName(component.name, component.kind).toLowerCase();
      if (component.name.toLowerCase() === target
        || component.name.toLowerCase() === base
        || fileName === target
        || fileName === base) {
        matches.push({ project, component });
      }
    }
  }
  const unique = [...new Map(matches.map(item => [`${item.project.name}\u0000${item.component.name}`, item])).values()];
  if (!unique.length) { return undefined; }
  if (unique.length > 1) {
    throw new Error(`VBE 模块 ${args.module} 不唯一：${unique.map(item => `${item.project.name}/${item.component.name}`).join(', ')}。请指定 project。`);
  }
  return unique[0];
}

async function resolveVbeTarget(
  options: ExtensionMcpBackendOptions,
  args: { project?: string; module: string },
  expectedKind?: VbeComponentKind,
): Promise<VbeTarget | undefined> {
  const raw = args.module.trim();
  if (isVbeUriText(raw)) {
    const parsed = parseVbeUri(raw);
    if (!parsed) { throw new Error(`无效的 VBE URI：${args.module}。`); }
    const kind = kindFromVbeUriExtension(parsed.extension);
    if (expectedKind && kind !== expectedKind) { return undefined; }
    return {
      project: parsed.project,
      component: parsed.component,
      kind,
      uri: buildVbeUri(parsed.project, parsed.component, kind),
    };
  }
  const liveProjects = await listLiveVbeProjects(options);
  if (!liveProjects) { return undefined; }
  const found = findLiveVbeComponent(liveProjects, args);
  if (!found) { return undefined; }
  if (expectedKind && found.component.kind !== expectedKind) { return undefined; }
  return {
    project: found.project.name,
    component: found.component.name,
    kind: found.component.kind,
    uri: buildVbeUri(found.project.name, found.component.name, found.component.kind),
    componentInfo: found.component,
  };
}

async function readVbeModule(options: ExtensionMcpBackendOptions, target: VbeTarget): Promise<McpModuleReadResult> {
  const client = vbeCodeClientFor(options);
  if (!client) { throw new Error('VBE 桥接服务未配置。'); }
  const result: VbeComponentCodeResult = await client.getComponentCode(target.project, target.component);
  const project = result.project || target.project;
  const name = result.component || target.component;
  const kind = result.kind ?? target.kind;
  const code = result.code;
  return {
    project,
    name,
    kind,
    uri: buildVbeUri(project, name, kind),
    relativePath: vbeComponentFileName(name, kind),
    code,
    lineCount: code.split(/\r?\n/).length,
  };
}

async function writeVbeModule(options: ExtensionMcpBackendOptions, target: VbeTarget, code: string): Promise<McpModuleWriteResult> {
  const client = vbeCodeClientFor(options);
  if (!client) { throw new Error('VBE 桥接服务未配置。'); }
  const result = await client.setComponentCode(target.project, target.component, code);
  const knownHash = target.componentInfo?.codeHash;
  return {
    project: target.project,
    name: target.component,
    uri: target.uri,
    codeHash: result.codeHash,
    bytes: Buffer.byteLength(code, 'utf8'),
    changed: knownHash ? knownHash !== result.codeHash : true,
  };
}

function isVbeDesignerSnapshot(value: unknown): value is VbeFormDesignerSnapshot {
  return value !== null && typeof value === 'object' && Array.isArray((value as { controls?: unknown }).controls);
}

function toFormDesignFromVbe(value: VbeFormDesignerSnapshot | FormDesign): FormDesign {
  return isVbeDesignerSnapshot(value) ? vbeSnapshotToFormDesign(value) : value;
}

export function createExtensionMcpBackend(options: ExtensionMcpBackendOptions = {}): McpToolBackend {
  return {
    async getProjectTree(projectFilter?: string): Promise<McpProjectTreeResult> {
      const liveProjects = await listLiveVbeProjects(options);
      let scanned: ScannedProject[] = [];
      try {
        const vs = loadVscode();
        scanned = await scanExtensionWorkspace(vs);
      } catch (error) {
        if (!liveProjects) { throw error; }
      }
      let projects = scanned;
      if (projectFilter !== undefined && projectFilter.trim() !== '') {
        const wanted = projectFilter.trim().toLowerCase();
        projects = scanned.filter(project =>
          project.name.toLowerCase() === wanted
          || normalizeForCompare(project.root).toLowerCase() === normalizeForCompare(projectFilter.trim()).toLowerCase()
          || path.basename(project.root).toLowerCase() === wanted);
      }
      const result: McpProjectTree[] = projects.map(project => ({
        name: project.name,
        root: project.root,
        errors: [...project.errors],
        config: project.config,
        modules: project.modules.map(module => ({
          name: module.name,
          kind: module.kind,
          uri: module.uri,
          relativePath: module.relativePath,
        })),
      }));
      if (liveProjects) {
        for (const live of liveProjects) {
          if (!projectMatchesQuery(live.name, live.fileName ?? '', projectFilter)) { continue; }
          let entry = result.find(project => project.name.toLowerCase() === live.name.toLowerCase());
          if (!entry) {
            entry = { name: live.name, root: live.fileName ?? '', errors: [], modules: [] };
            result.push(entry);
          }
          const seen = new Set(entry.modules.map(module => module.name.toLowerCase()));
          for (const component of live.components ?? []) {
            const key = component.name.toLowerCase();
            if (seen.has(key)) { continue; }
            seen.add(key);
            const module: McpProjectModule = {
              name: component.name,
              kind: component.kind,
              uri: buildVbeUri(live.name, component.name, component.kind),
              relativePath: vbeComponentFileName(component.name, component.kind),
            };
            if (component.sheetName) { module.sheetName = component.sheetName; }
            if (typeof component.lineCount === 'number') { module.lineCount = component.lineCount; }
            entry.modules.push(module);
          }
        }
      }
      for (const project of result) {
        project.modules.sort((a, b) => a.relativePath.localeCompare(b.relativePath));
      }
      return { projects: result };
    },

    async readModule(args): Promise<McpModuleReadResult> {
      if (isVbeUriText(args.module)) {
        const target = await resolveVbeTarget(options, args);
        if (target) { return await readVbeModule(options, target); }
      }
      const vs = tryLoadVscode();
      if (vs) {
        try {
          const { project, module } = await resolveExtensionModule(vs, args);
          const { text } = await readExtensionModuleDocument(vs, module.uri);
          return {
            project: project.name,
            name: module.name,
            kind: module.kind,
            uri: module.uri,
            relativePath: module.relativePath,
            code: text,
            lineCount: text.split(/\r?\n/).length,
          };
        } catch (error) {
          const target = await resolveVbeTarget(options, args);
          if (target) { return await readVbeModule(options, target); }
          throw error;
        }
      }
      const target = await resolveVbeTarget(options, args);
      if (target) { return await readVbeModule(options, target); }
      loadVscode();
      throw new Error(`找不到模块：${args.module}。`);
    },

    async writeModule(args): Promise<McpModuleWriteResult> {
      if (isVbeUriText(args.module)) {
        const target = await resolveVbeTarget(options, args);
        if (target) { return await writeVbeModule(options, target, args.code); }
      }
      const vs = tryLoadVscode();
      if (vs) {
        try {
          const { project, module } = await resolveExtensionModule(vs, args);
          const { document } = await readExtensionModuleDocument(vs, module.uri);
          const changed = await writeExtensionModuleDocument(vs, document, args.code);
          return {
            project: project.name,
            name: module.name,
            uri: module.uri,
            codeHash: computeVbeHash(args.code),
            bytes: Buffer.byteLength(args.code, 'utf8'),
            changed,
          };
        } catch (error) {
          const target = await resolveVbeTarget(options, args);
          if (target) { return await writeVbeModule(options, target, args.code); }
          throw error;
        }
      }
      const target = await resolveVbeTarget(options, args);
      if (target) { return await writeVbeModule(options, target, args.code); }
      loadVscode();
      throw new Error(`找不到模块：${args.module}。`);
    },

    async formatModule(args): Promise<McpModuleFormatResult> {
      const vs = loadVscode();
      const { project, module } = await resolveExtensionModule(vs, args);
      const { document, text } = await readExtensionModuleDocument(vs, module.uri);
      const formatted = formatVba(text, toFormatOptions(args.options));
      const changed = formatted !== text;
      let written = false;
      if (args.write === true && changed) {
        written = await writeExtensionModuleDocument(vs, document, formatted);
      }
      return {
        project: project.name,
        module: module.name,
        uri: module.uri,
        code: formatted,
        changed,
        written,
      };
    },

    async getDiagnostics(args): Promise<McpDiagnosticsResult> {
      const vs = loadVscode();
      const projects = await scanExtensionWorkspace(vs);
      let projectFilter: ScannedProject | undefined;
      if (args.project !== undefined && args.project.trim() !== '') {
        projectFilter = findScannedProject(projects, args.project);
        if (!projectFilter) { throw new Error(`找不到工程：${args.project}。`); }
      }
      let moduleUriFilter: string | undefined;
      if (args.module !== undefined && args.module.trim() !== '') {
        moduleUriFilter = resolveScannedModule(projects, { project: args.project, module: args.module }).module.uri;
      }
      const allowedUris = new Set<string>();
      for (const project of projects) {
        if (projectFilter && project !== projectFilter) { continue; }
        for (const module of project.modules) {
          if (moduleUriFilter && module.uri !== moduleUriFilter) { continue; }
          allowedUris.add(module.uri);
        }
      }
      const items: McpDiagnosticItem[] = [];
      for (const [uri, diagnostics] of vs.languages.getDiagnostics()) {
        const uriText = uri.toString();
        if (!allowedUris.has(uriText) || !/\.(bas|cls|frm)$/i.test(uri.path)) { continue; }
        const project = projectOfModule(projects, uriText);
        const module = moduleOfUri(projects, uriText);
        for (const diagnostic of diagnostics) {
          const item: McpDiagnosticItem = {
            uri: uriText,
            line: diagnostic.range.start.line + 1,
            character: diagnostic.range.start.character + 1,
            endLine: diagnostic.range.end.line + 1,
            endCharacter: diagnostic.range.end.character + 1,
            severity: severityFromVscode(diagnostic.severity),
            message: diagnostic.message,
          };
          if (project) { item.project = project.name; }
          if (module) { item.module = module.name; }
          if (diagnostic.code !== undefined) {
            const code = diagnosticCodeOf(diagnostic.code);
            if (code !== undefined) { item.code = code; }
          }
          if (diagnostic.source !== undefined) { item.source = diagnostic.source; }
          items.push(item);
        }
      }
      return { diagnostics: items, total: items.length, truncated: false };
    },

    async searchSymbols(args): Promise<McpSymbolSearchResult> {
      const vs = loadVscode();
      const limit = Math.min(Math.max(Math.trunc(args.limit ?? 100), 1), 500);
      let infos: SymbolInformation[];
      const viaCommand = async (): Promise<SymbolInformation[]> =>
        await vs.commands.executeCommand<SymbolInformation[]>('vscode.executeWorkspaceSymbolProvider', args.query) ?? [];
      if (options.client) {
        try {
          infos = await options.client.sendRequest<SymbolInformation[]>('workspace/symbol', { query: args.query }) ?? [];
        } catch {
          infos = await viaCommand();
        }
      } else {
        infos = await viaCommand();
      }
      const projects = await scanExtensionWorkspace(vs).catch(() => [] as ScannedProject[]);
      let projectFilter: ScannedProject | undefined;
      if (args.project !== undefined && args.project.trim() !== '') {
        projectFilter = findScannedProject(projects, args.project);
        if (!projectFilter) { throw new Error(`找不到工程：${args.project}。`); }
      }
      const matched: McpSymbolItem[] = [];
      for (const info of infos) {
        const uri = info.location.uri.toString();
        const project = projectOfModule(projects, uri);
        if (projectFilter && project !== projectFilter) { continue; }
        const item: McpSymbolItem = {
          name: info.name,
          kind: symbolKindName(info.kind),
          kindNumber: info.kind,
          uri,
          line: info.location.range.start.line + 1,
          character: info.location.range.start.character + 1,
        };
        if (project) { item.project = project.name; }
        if (info.containerName) { item.containerName = info.containerName; }
        matched.push(item);
      }
      return {
        query: args.query,
        symbols: matched.slice(0, limit),
        total: matched.length,
        truncated: matched.length > limit,
      };
    },

    async findReferences(args): Promise<McpReferencesResult> {
      const vs = loadVscode();
      if (!Number.isInteger(args.line) || args.line < 0 || !Number.isInteger(args.character) || args.character < 0) {
        throw new Error('line 和 character 必须是非负整数。');
      }
      let locations: Location[];
      if (options.client) {
        locations = await options.client.sendRequest<Location[]>('textDocument/references', {
          textDocument: { uri: args.uri },
          position: { line: args.line, character: args.character },
          context: { includeDeclaration: args.includeDeclaration !== false },
        }) ?? [];
      } else {
        locations = await vs.commands.executeCommand<Location[]>(
          'vscode.executeReferenceProvider',
          vs.Uri.parse(args.uri),
          new vs.Position(args.line, args.character),
        ) ?? [];
      }
      const projects = await scanExtensionWorkspace(vs).catch(() => [] as ScannedProject[]);
      const references: McpReferenceItem[] = locations.map(location => {
        const uri = location.uri.toString();
        const project = projectOfModule(projects, uri);
        const module = moduleOfUri(projects, uri);
        const item: McpReferenceItem = {
          uri,
          line: location.range.start.line + 1,
          character: location.range.start.character + 1,
          endLine: location.range.end.line + 1,
          endCharacter: location.range.end.character + 1,
        };
        if (project) { item.project = project.name; }
        if (module) { item.module = module.name; }
        return item;
      });
      return { references, total: references.length };
    },

    async runMacro(args): Promise<unknown> {
      return requireVbeCall(
        options,
        transport => transport.runMacro(args.project, args.component, args.procedure, args.args),
        api => api.vbe.runMacro(args.project, args.component, args.procedure, args.args),
      );
    },

    async evaluateImmediate(args): Promise<unknown> {
      return requireVbeCall(
        options,
        transport => transport.evalImmediate(args.project, args.expression),
        api => api.vbe.evalImmediate(args.project, args.expression),
      );
    },

    async getFormDesign(args): Promise<McpFormDesignResult> {
      const vbeTarget = await resolveVbeTarget(options, args, 'form');
      if (vbeTarget) {
        const forms = options.api?.forms;
        if (forms?.getFormDesign) {
          const value = await forms.getFormDesign(vbeTarget.project, vbeTarget.component);
          return {
            project: vbeTarget.project,
            module: vbeTarget.component,
            kind: 'form',
            uri: vbeTarget.uri,
            design: toFormDesignFromVbe(value),
            inferred: false,
          };
        }
        const transport = vbeTransportFor(options);
        if (transport) {
          const snapshot = await transport.getFormDesigner(vbeTarget.project, vbeTarget.component);
          return {
            project: vbeTarget.project,
            module: vbeTarget.component,
            kind: 'form',
            uri: vbeTarget.uri,
            design: vbeSnapshotToFormDesign(snapshot),
            inferred: false,
          };
        }
        if (isVbeUriText(args.module)) { throw new Error('VBE 窗体设计服务未配置。'); }
      }
      const vs = loadVscode();
      const { project, module } = await resolveExtensionModule(vs, args);
      const { text } = await readExtensionModuleDocument(vs, module.uri);
      let design = parseFormDesign(text);
      let inferred = false;
      if (!design.root) {
        const candidate = inferFormDesignFromCode(text, module.name);
        if (candidate.root) { design = candidate; inferred = true; }
      }
      return {
        project: project.name,
        module: module.name,
        kind: module.kind,
        uri: module.uri,
        design,
        inferred,
      };
    },

    async updateFormControl(args): Promise<unknown> {
      validateControlInFormProperties(args.properties);
      const vbeTarget = await resolveVbeTarget(options, args, 'form');
      if (vbeTarget) {
        const forms = options.api?.forms;
        if (forms?.updateFormControl) {
          const value = await forms.updateFormControl(vbeTarget.project, vbeTarget.component, args.controlName, args.properties);
          return {
            project: vbeTarget.project,
            module: vbeTarget.component,
            uri: vbeTarget.uri,
            controlName: args.controlName,
            updated: true,
            design: toFormDesignFromVbe(value),
          };
        }
        const transport = vbeTransportFor(options);
        if (transport) {
          const snapshot = await transport.setFormControl(vbeTarget.project, vbeTarget.component, args.controlName, args.properties);
          return {
            project: vbeTarget.project,
            module: vbeTarget.component,
            uri: vbeTarget.uri,
            controlName: args.controlName,
            updated: true,
            design: vbeSnapshotToFormDesign(snapshot),
          };
        }
        if (isVbeUriText(args.module)) { throw new Error('VBE 窗体设计服务未配置。'); }
      }
      const vs = loadVscode();
      const { project, module } = await resolveExtensionModule(vs, args);
      const { document, text } = await readExtensionModuleDocument(vs, module.uri);
      const result = updateControlInFormText(text, args.controlName, args.properties);
      const updated = await writeExtensionModuleDocument(vs, document, result.code);
      return {
        project: project.name,
        module: module.name,
        uri: module.uri,
        controlName: args.controlName,
        updated,
        changedProperties: result.changedProperties,
        addedProperties: result.addedProperties,
        design: result.design,
      };
    },

    async syncVbe(args): Promise<unknown> {
      const action = args.action ?? 'status';
      if (action !== 'status' && action !== 'syncNow' && action !== 'pullAll' && action !== 'pushAll') {
        throw new Error(`未知同步动作：${action}。`);
      }
      if (options.api) {
        if (action === 'status') {
          const [vbe, mappings, conflicts] = await Promise.all([
            Promise.resolve(options.api.vbe.getStatus()),
            options.api.sync.getMappings(),
            options.api.sync.getConflicts(),
          ]);
          return { action, vbe, mappings, conflicts };
        }
        if (action === 'syncNow') { return await options.api.sync.syncNow(args.project, args.component); }
        if (action === 'pullAll') { return await options.api.sync.pullAll(args.project); }
        return await options.api.sync.pushAll(args.project);
      }
      const syncProvider: VbeSyncProvider | undefined = options.sync;
      const transport = vbeTransportFor(options);
      if (action === 'status') {
        let mappings: VbeSyncMapping[] = [];
        let conflicts: VbeSyncConflict[] = [];
        try { if (syncProvider) { mappings = await syncProvider.getMappings(); conflicts = await syncProvider.getConflicts(); } } catch { /* status 报告为空 */ }
        let connected = false;
        let message: string | undefined;
        let projects: unknown;
        if (transport) {
          try { projects = await transport.listProjects(); connected = true; }
          catch (error) { message = errorMessage(error); }
        } else {
          message = 'VBE 同步服务未配置。';
        }
        return { action, connected, mappings, conflicts, projects, message };
      }
      if (!syncProvider) { throw new Error('VBE 同步服务未配置。'); }
      if (action === 'syncNow') {
        if (!syncProvider.syncNow) { throw new Error('VBE 同步服务不支持 syncNow。'); }
        return await syncProvider.syncNow(args.project, args.component);
      }
      if (action === 'pullAll') {
        if (!syncProvider.pullAll) { throw new Error('VBE 同步服务不支持 pullAll。'); }
        return await syncProvider.pullAll(args.project);
      }
      if (!syncProvider.pushAll) { throw new Error('VBE 同步服务不支持 pushAll。'); }
      return await syncProvider.pushAll(args.project);
    },
  };
}

/* -------------------------------------------------------------------------- */
/* 本地 Streamable HTTP MCP 桥                                                 */
/* -------------------------------------------------------------------------- */

export interface McpBridgeHandle {
  readonly server: Server;
  readonly host: string;
  readonly port: number;
  readonly token: string;
  readonly url: string;
  readonly healthUrl: string;
  readonly serverInfo: { name: string; version: string };
  readonly tools: readonly string[];
  getServerInfo(): McpServerInfo;
  dispose(): Promise<void>;
}

export interface McpBridgeOptions {
  backend?: McpToolBackend;
  deps?: ExtensionMcpBackendOptions;
  host?: string;
  port?: number;
  token?: string;
  guard?: () => void;
  serverInfo?: { name: string; version: string };
  protocolVersion?: string;
  registerProvider?: boolean;
}

const BASE_HEADERS: Record<string, string> = {
  'Cache-Control': 'no-store',
  'X-Content-Type-Options': 'nosniff',
};

function sendJson(response: ServerResponse, status: number, body: unknown, extraHeaders: Record<string, string> = {}): void {
  const payload = JSON.stringify(body);
  response.writeHead(status, {
    ...BASE_HEADERS,
    'Content-Type': 'application/json; charset=utf-8',
    'Content-Length': String(Buffer.byteLength(payload, 'utf8')),
    ...extraHeaders,
  });
  response.end(payload);
}

class BodyTooLargeError extends Error {}

async function readRequestBody(request: IncomingMessage, limit: number): Promise<string> {
  const chunks: Buffer[] = [];
  let size = 0;
  for await (const chunk of request) {
    const buffer = typeof chunk === 'string' ? Buffer.from(chunk) : chunk as Buffer;
    size += buffer.length;
    if (size > limit) { throw new BodyTooLargeError('Request body too large'); }
    chunks.push(buffer);
  }
  return Buffer.concat(chunks).toString('utf8');
}

function isAuthorized(request: IncomingMessage, token: string): boolean {
  const header = request.headers.authorization;
  const value = Array.isArray(header) ? header[0] : header;
  const match = /^Bearer\s+(.+)$/i.exec(value?.trim() ?? '');
  if (!match) { return false; }
  const supplied = Buffer.from(match[1]!.trim(), 'utf8');
  const expected = Buffer.from(token, 'utf8');
  return supplied.length === expected.length && timingSafeEqual(supplied, expected);
}

/**
 * 启动仅监听本地回环地址的 Streamable HTTP MCP 桥。
 * 默认生成每次会话随机 bearer token；`tools/call` 在路由层强制 bearer 与工作区信任检查。
 * 在 VS Code 扩展宿主内默认注册 `vbadminx-mcp` MCP 服务器定义提供器。
 */
export async function startMcpBridge(options: McpBridgeOptions = {}): Promise<McpBridgeHandle> {
  const host = options.host ?? '127.0.0.1';
  const port = options.port ?? 0;
  const token = options.token ?? randomBytes(32).toString('hex');
  const serverInfo = options.serverInfo ?? { name: MCP_SERVER_NAME, version: MCP_SERVER_VERSION };
  const backend = options.backend ?? createExtensionMcpBackend(options.deps ?? {});
  const guard = options.guard ?? (() => {
    const vs = loadVscode();
    if (!vs.workspace.isTrusted) { throw new Error('先信任工作区，再调用 VBAdminx MCP 工具。'); }
  });
  const router = new McpRouter(backend, {
    guard,
    serverInfo,
    protocolVersion: options.protocolVersion ?? MCP_PROTOCOL_VERSION,
  });

  let providerDisposable: { dispose(): void } | undefined;
  let disposed = false;

  const handleRequest = async (request: IncomingMessage, response: ServerResponse): Promise<void> => {
    const method = request.method ?? 'GET';
    const pathname = new URL(request.url ?? '/', 'http://127.0.0.1').pathname;
    if (pathname === '/health') {
      if (method !== 'GET') {
        sendJson(response, 405, { error: 'method not allowed' }, { Allow: 'GET' });
        return;
      }
      sendJson(response, 200, {
        ok: true,
        name: serverInfo.name,
        version: serverInfo.version,
        protocolVersion: options.protocolVersion ?? MCP_PROTOCOL_VERSION,
        tools: MCP_TOOLS.map(tool => tool.name),
        resources: ['vba://projects', MCP_MODULE_RESOURCE_TEMPLATE],
      });
      return;
    }
    if (pathname === '/mcp' || pathname === '/bridge') {
      if (method !== 'POST') {
        sendJson(response, 405, { error: 'method not allowed' }, { Allow: 'POST' });
        return;
      }
      if (!isAuthorized(request, token)) {
        sendJson(response, 401, { error: 'unauthorized' }, { 'WWW-Authenticate': 'Bearer realm="vbadminx-mcp"' });
        return;
      }
      let body: string;
      try {
        body = await readRequestBody(request, MAX_MCP_BODY_BYTES);
      } catch (error) {
        if (error instanceof BodyTooLargeError) {
          sendJson(response, 413, { jsonrpc: '2.0', id: null, error: { code: JsonRpcErrorCode.ServerError, message: 'Request body too large' } });
          return;
        }
        throw error;
      }
      if (!body.trim()) {
        sendJson(response, 400, { jsonrpc: '2.0', id: null, error: { code: JsonRpcErrorCode.ParseError, message: 'Parse error' } });
        return;
      }
      let parsed: unknown;
      try { parsed = JSON.parse(body); }
      catch {
        sendJson(response, 400, { jsonrpc: '2.0', id: null, error: { code: JsonRpcErrorCode.ParseError, message: 'Parse error' } });
        return;
      }
      const result = await router.handle(parsed);
      if (result === null) {
        response.writeHead(202, BASE_HEADERS);
        response.end();
        return;
      }
      sendJson(response, 200, result);
      return;
    }
    sendJson(response, 404, { error: 'not found' });
  };

  const server = createServer((request, response) => {
    void handleRequest(request, response).catch(error => {
      if (!response.headersSent) { sendJson(response, 500, { error: errorMessage(error) }); }
      else { try { response.end(); } catch { /* 响应已中断 */ } }
    });
  });

  await new Promise<void>((resolve, reject) => {
    const onError = (error: Error): void => { server.off('listening', onListening); reject(error); };
    const onListening = (): void => { server.off('error', onError); resolve(); };
    server.once('error', onError);
    server.once('listening', onListening);
    server.listen(port, host);
  });

  const address = server.address();
  if (!address || typeof address === 'string') {
    server.close();
    throw new Error('无法确定 MCP 桥监听端口。');
  }
  const actualPort = address.port;
  const url = `http://${host}:${actualPort}/mcp`;
  const healthUrl = `http://${host}:${actualPort}/health`;
  const tools = MCP_TOOLS.map(tool => tool.name);

  const handle: McpBridgeHandle = {
    server,
    host,
    port: actualPort,
    token,
    url,
    healthUrl,
    serverInfo: { ...serverInfo },
    tools,
    getServerInfo: () => ({
      name: serverInfo.name,
      version: serverInfo.version,
      enabled: true,
      running: server.listening,
      url,
      tools: [...tools],
      resources: ['vba://projects', MCP_MODULE_RESOURCE_TEMPLATE],
    }),
    dispose: async () => {
      if (disposed) { return; }
      disposed = true;
      try { providerDisposable?.dispose(); } catch { /* 忽略注销失败 */ }
      if (!server.listening) { return; }
      await new Promise<void>((resolve, reject) => {
        server.close(error => error ? reject(error) : resolve());
        server.closeAllConnections?.();
      });
    },
  };

  if (options.registerProvider !== false) {
    try { providerDisposable = registerVbaMcpServerDefinitionProvider(handle); }
    catch { providerDisposable = undefined; }
  }

  return handle;
}

/**
 * 注册 VS Code 原生 MCP 服务器定义提供器（id `vbadminx-mcp`），
 * 返回使用 Streamable HTTP 与 bearer 头的 `McpHttpServerDefinition`。
 * 在旧宿主或非 VS Code 环境下返回 undefined。
 */
export function registerVbaMcpServerDefinitionProvider(handle: McpBridgeHandle): vscode.Disposable | undefined {
  const vs = tryLoadVscode();
  if (!vs || typeof vs.lm?.registerMcpServerDefinitionProvider !== 'function') { return undefined; }
  if (typeof vs.McpHttpServerDefinition !== 'function') { return undefined; }
  return vs.lm.registerMcpServerDefinitionProvider(MCP_PROVIDER_ID, {
    provideMcpServerDefinitions: () => [
      new vs.McpHttpServerDefinition(
        'VBAdminx VBE MCP',
        vs.Uri.parse(handle.url),
        { Authorization: `Bearer ${handle.token}` },
        handle.serverInfo.version,
      ),
    ],
    resolveMcpServerDefinition: server => server,
  });
}
