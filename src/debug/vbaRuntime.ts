import { stripVbeHeaders } from '../vbe/types';

/**
 * 纯 TypeScript 的 VBA 调试运行时（不依赖 vscode，可在 node:test 中直接测试）。
 *
 * 设计目标：
 * - 容错解析本工程支持范围内的 VBA 子集（模块、过程、块结构、表达式与常用内建函数）；
 * - 提供断点、单步（Step Into/Over/Out）、调用栈、作用域/变量读取与修改、暂停；
 * - 提供 Immediate Window（Debug Console）求值与语句执行；
 * - 提供真实 VBE 调试所用的代码插桩与协作式调试辅助模块生成。
 *
 * 注意：这是调试用解释器，不是完整的 VBA 编译器，也不替代 VBE/Office 的运行时语义。
 */

// ---------------------------------------------------------------------------
// 公共类型
// ---------------------------------------------------------------------------

export type VbaValue = number | string | boolean | undefined | null | VbaArray;

export class VbaArray {
  constructor(public items: VbaValue[], public lower = 0) {}

  get upper(): number {
    return this.lower + this.items.length - 1;
  }

  get(index: number): VbaValue {
    const offset = index - this.lower;
    if (offset < 0 || offset >= this.items.length) {
      throw new VbaRuntimeError(`Subscript out of range: ${index}`);
    }
    return this.items[offset]!;
  }

  set(index: number, value: VbaValue): void {
    const offset = index - this.lower;
    if (offset < 0 || offset >= this.items.length) {
      throw new VbaRuntimeError(`Subscript out of range: ${index}`);
    }
    this.items[offset] = value;
  }
}

export class VbaRuntimeError extends Error {
  constructor(message: string, public readonly line?: number, public readonly moduleName?: string) {
    super(message);
    this.name = 'VbaRuntimeError';
  }
}

export interface VbaModuleSource {
  name: string;
  code: string;
  file?: string;
  kind?: string;
}

export interface VbaModuleInfo {
  name: string;
  file?: string;
  procedures: Array<{ name: string; kind: string; startLine: number; endLine: number }>;
}

export interface VbaBreakpointInfo {
  line: number;
  verified: boolean;
}

export type VbaStopReason =
  | 'entry'
  | 'breakpoint'
  | 'step'
  | 'pause'
  | 'exception'
  | 'completed'
  | 'terminated'
  | 'running';

export interface VbaExecutionStop {
  reason: VbaStopReason;
  description?: string;
  text?: string;
  line?: number;
  file?: string;
  procedure?: string;
  value?: string;
}

export interface VbaRuntimeEvent {
  type: 'output';
  text: string;
  category: 'stdout' | 'stderr';
}

export interface VbaStackFrame {
  id: number;
  name: string;
  procedure: string;
  moduleName: string;
  file: string;
  line: number;
  column: number;
}

export interface VbaScope {
  name: string;
  variablesReference: number;
  expensive: boolean;
  presentationHint?: 'locals' | 'arguments' | 'registers';
}

export interface VbaVariable {
  name: string;
  value: string;
  type: string;
  variablesReference: number;
  evaluateName?: string;
}

export interface VbaImmediateResult {
  result: string;
  type: string;
  variablesReference: number;
  value?: VbaValue;
  emittedOutput: boolean;
}

export interface VbaExpressionResult {
  result: string;
  type: string;
  variablesReference: number;
  value?: VbaValue;
}

export interface VbeInstrumentationLineMap {
  /** 插桩后行号（1 基）→ 原始行号（1 基）。插入的探针行映射到其保护的原始行。 */
  instrumentedToOriginal: Record<number, number>;
  /** 原始行号（1 基）→ 插桩后行号（1 基）；有探针时指向探针行，否则指向平移后的原行。 */
  originalToInstrumented: Record<number, number>;
  /** 所有插入探针的行号（插桩后 1 基）。 */
  insertedLines: number[];
}

export interface VbeInstrumentationResult {
  instrumentedCode: string;
  lineMap: VbeInstrumentationLineMap;
}

export interface VbaRuntimeOptions {
  modules?: VbaModuleSource[];
}

// ---------------------------------------------------------------------------
// 内部词法 / AST 类型
// ---------------------------------------------------------------------------

type TokenKind = 'ident' | 'number' | 'string' | 'op';

interface Token {
  kind: TokenKind;
  text: string;
  value?: string | number;
  line: number;
  col: number;
}

interface RawStatement {
  tokens: Token[];
  line: number;
  endLine: number;
}

interface ModuleOptions {
  explicit: boolean;
  compareText: boolean;
  base: number;
}

type ExitKind = 'sub' | 'function' | 'property' | 'for' | 'do' | 'while';

interface DimBound {
  lower?: Expr;
  upper: Expr;
}

interface VarDecl {
  name: string;
  typeName?: string;
  dims?: DimBound[];
  init?: Expr;
}

interface ConstDecl {
  name: string;
  typeName?: string;
  value: Expr;
}

interface Param {
  name: string;
  byRef: boolean;
  optional: boolean;
  paramArray: boolean;
  typeName?: string;
  defaultValue?: Expr;
}

interface CallArg {
  name?: string;
  expr: Expr;
  omitted?: boolean;
}

type Expr =
  | { kind: 'literal'; value: VbaValue }
  | { kind: 'var'; name: string; line: number }
  | { kind: 'call'; name: string; args: CallArg[]; line: number }
  | { kind: 'unary'; op: '-' | '+'; operand: Expr }
  | { kind: 'not'; operand: Expr }
  | { kind: 'binary'; op: string; left: Expr; right: Expr }
  | { kind: 'member'; object: Expr; name: string; line: number };

interface LValueTarget {
  name: string;
  indices?: Expr[];
  line: number;
}

interface PrintPart {
  expr?: Expr;
  sep?: ',' | ';';
}

interface CaseTest {
  kind: 'value' | 'range' | 'is';
  expr?: Expr;
  from?: Expr;
  to?: Expr;
  op?: string;
}

interface SelectCaseClause {
  tests: 'else' | CaseTest[];
  body: Stmt[];
}

type Stmt =
  | { kind: 'assign'; target: LValueTarget; value: Expr; isSet: boolean; line: number; endLine: number }
  | { kind: 'call'; name: string; args: CallArg[]; line: number; endLine: number }
  | { kind: 'print'; parts: PrintPart[]; line: number; endLine: number }
  | { kind: 'if'; branches: Array<{ cond: Expr; body: Stmt[] }>; elseBody?: Stmt[]; line: number; endLine: number }
  | { kind: 'for'; varName: string; start: Expr; end: Expr; step?: Expr; body: Stmt[]; line: number; endLine: number }
  | { kind: 'foreach'; varName: string; collection: Expr; body: Stmt[]; line: number; endLine: number }
  | { kind: 'do'; pre?: { until: boolean; cond: Expr }; post?: { until: boolean; cond: Expr }; body: Stmt[]; line: number; endLine: number }
  | { kind: 'while'; cond: Expr; body: Stmt[]; line: number; endLine: number }
  | { kind: 'select'; expr: Expr; cases: SelectCaseClause[]; line: number; endLine: number }
  | { kind: 'exit'; what: ExitKind; line: number; endLine: number }
  | { kind: 'dim'; decls: VarDecl[]; line: number; endLine: number }
  | { kind: 'const'; decls: ConstDecl[]; line: number; endLine: number }
  | { kind: 'redim'; preserve: boolean; decls: VarDecl[]; line: number; endLine: number }
  | { kind: 'end'; line: number; endLine: number }
  | { kind: 'unsupported'; text: string; line: number; endLine: number }
  | { kind: 'noop'; line: number; endLine: number };

type ProcedureKind = 'sub' | 'function' | 'propertyGet' | 'propertyLet' | 'propertySet';

interface Procedure {
  name: string;
  kind: ProcedureKind;
  params: Param[];
  returnType?: string;
  body: Stmt[];
  startLine: number;
  endLine: number;
  module: ModuleRuntime;
}

interface GlobalDecl {
  name: string;
  typeName?: string;
  dims?: DimBound[];
  isConst: boolean;
  init?: Expr;
}

interface ModuleRuntime {
  name: string;
  file?: string;
  kind?: string;
  options: ModuleOptions;
  globals: Map<string, Slot>;
  globalDecls: GlobalDecl[];
  procedures: Map<string, Procedure>;
  aliases: Set<string>;
  lineCount: number;
}

interface Slot {
  name: string;
  value: VbaValue;
  typeName?: string;
  isConst?: boolean;
}

interface Frame {
  id: number;
  proc: Procedure;
  module: ModuleRuntime;
  locals: Map<string, Slot>;
  returnSlot?: Slot;
  line: number;
  endLine: number;
  currentStmt?: Stmt;
}

interface EvaluatedArg {
  value?: VbaValue;
  slot?: Slot;
  omitted?: boolean;
}

interface RuntimeYield {
  kind: 'statement';
  frame: Frame;
  stmt: Stmt;
}

type RefTarget =
  | { kind: 'scope'; frameId: number; scope: 'locals' | 'module' }
  | { kind: 'value'; value: VbaValue };

class ExitSignal {
  constructor(public readonly kind: ExitKind) {}
}

class VbaEndSignal extends Error {}

const NOT_BUILTIN = Symbol('not-builtin');
const NOT_FOUND = Symbol('not-found');

// ---------------------------------------------------------------------------
// 通用工具
// ---------------------------------------------------------------------------

function lower(value: string | undefined): string {
  return (value ?? '').toLowerCase();
}

function firstWord(tokens: Token[] | undefined): string {
  const token = tokens?.[0];
  return token && token.kind === 'ident' ? lower(token.text) : '';
}

function tokenIsWord(token: Token | undefined, word: string): boolean {
  return token !== undefined && token.kind === 'ident' && lower(token.text) === word;
}

function tokenIsOp(token: Token | undefined, op: string): boolean {
  return token !== undefined && token.kind === 'op' && token.text === op;
}

function escapeRegExp(text: string): string {
  return text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function normalizePathLike(value: string): string {
  let result = value.trim().replace(/\\/g, '/');
  if (/^file:\/\//i.test(result)) {
    try {
      result = decodeURIComponent(new URL(result).pathname);
    } catch {
      /* 保留原始文本 */
    }
  }
  return result.replace(/\/+$/, '').toLowerCase();
}

function pathBasename(value: string): string {
  const normalized = value.trim().replace(/\\/g, '/').replace(/\/+$/, '');
  const index = normalized.lastIndexOf('/');
  return index >= 0 ? normalized.slice(index + 1) : normalized;
}

function stripExtension(value: string): string {
  return value.replace(/\.(?:bas|cls|frm)$/i, '');
}

function normalizeTypeName(typeName: string | undefined): string | undefined {
  const trimmed = typeName?.trim();
  return trimmed ? trimmed : undefined;
}

function typeIsNumeric(typeName: string | undefined): boolean {
  const t = lower(typeName).replace(/\s+/g, '');
  return ['byte', 'integer', 'long', 'longlong', 'longptr', 'single', 'double', 'currency', 'decimal'].includes(t);
}

function typeIsString(typeName: string | undefined): boolean {
  return lower(typeName).replace(/\s+/g, '').startsWith('string');
}

function typeIsBoolean(typeName: string | undefined): boolean {
  return lower(typeName).replace(/\s+/g, '').startsWith('boolean');
}

function bankersRound(value: number): number {
  if (!Number.isFinite(value)) { return value; }
  const floor = Math.floor(value);
  const diff = value - floor;
  if (diff < 0.5) { return floor; }
  if (diff > 0.5) { return floor + 1; }
  return floor % 2 === 0 ? floor : floor + 1;
}

function formatNumber(value: number): string {
  if (!Number.isFinite(value)) {
    if (Number.isNaN(value)) { return 'NaN'; }
    return value > 0 ? 'Infinity' : '-Infinity';
  }
  if (Object.is(value, -0)) { return '0'; }
  if (Number.isInteger(value)) { return String(value); }
  const text = String(Number(value.toPrecision(15)));
  return text === '-0' ? '0' : text;
}

function formatDisplayValue(value: VbaValue, quoteStrings: boolean): string {
  if (value === undefined) { return 'Empty'; }
  if (value === null) { return 'Nothing'; }
  if (typeof value === 'boolean') { return value ? 'True' : 'False'; }
  if (typeof value === 'number') { return formatNumber(value); }
  if (typeof value === 'string') {
    return quoteStrings ? `"${value.replace(/"/g, '""')}"` : value;
  }
  return 'Variant()';
}

function formatPrintValue(value: VbaValue): string {
  if (value === undefined) { return ''; }
  if (value === null) { return 'Null'; }
  if (typeof value === 'boolean') { return value ? 'True' : 'False'; }
  if (typeof value === 'number') { return formatNumber(value); }
  if (typeof value === 'string') { return value; }
  return 'Variant()';
}

function inferTypeName(value: VbaValue): string {
  if (value === undefined) { return 'Empty'; }
  if (value === null) { return 'Nothing'; }
  if (typeof value === 'boolean') { return 'Boolean'; }
  if (typeof value === 'string') { return 'String'; }
  if (typeof value === 'number') {
    return Number.isInteger(value) && value >= -2147483648 && value <= 2147483647 ? 'Long' : 'Double';
  }
  return 'Variant()';
}

function truthy(value: VbaValue): boolean {
  if (value === undefined || value === null) { return false; }
  if (typeof value === 'boolean') { return value; }
  if (typeof value === 'number') { return value !== 0; }
  if (typeof value === 'string') {
    const trimmed = value.trim().toLowerCase();
    if (trimmed === 'true') { return true; }
    if (trimmed === 'false' || trimmed === '') { return false; }
    const numeric = Number(value);
    return Number.isFinite(numeric) ? numeric !== 0 : false;
  }
  return true;
}

function parseNumericString(value: string): number | undefined {
  const trimmed = value.trim();
  if (!trimmed) { return undefined; }
  if (/^&[hH][0-9a-fA-F]+$/.test(trimmed)) { return Number.parseInt(trimmed.slice(2), 16); }
  if (/^&[oO][0-7]+$/.test(trimmed)) { return Number.parseInt(trimmed.slice(2), 8); }
  if (/^&[bB][01]+$/.test(trimmed)) { return Number.parseInt(trimmed.slice(2), 2); }
  if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eEdD][+-]?\d+)?$/.test(trimmed)) { return undefined; }
  const normalized = trimmed.replace(/[dD]/, 'e');
  const number = Number(normalized);
  return Number.isFinite(number) ? number : undefined;
}

function toNumberValue(value: VbaValue): number {
  if (value === undefined) { return 0; }
  if (value === null) { throw new VbaRuntimeError('Invalid use of Null'); }
  if (typeof value === 'number') { return value; }
  if (typeof value === 'boolean') { return value ? -1 : 0; }
  if (typeof value === 'string') {
    const parsed = parseNumericString(value);
    if (parsed === undefined) { throw new VbaRuntimeError(`Type mismatch: "${value}"`); }
    return parsed;
  }
  throw new VbaRuntimeError('Type mismatch');
}

function toIntegerValue(value: VbaValue): number {
  return bankersRound(toNumberValue(value));
}

function toStrValue(value: VbaValue): string {
  if (value === undefined) { return ''; }
  if (value === null) { throw new VbaRuntimeError('Invalid use of Null'); }
  if (typeof value === 'string') { return value; }
  if (typeof value === 'boolean') { return value ? 'True' : 'False'; }
  if (typeof value === 'number') { return formatNumber(value); }
  throw new VbaRuntimeError('Type mismatch');
}

function coerceValue(value: VbaValue, typeName: string | undefined): VbaValue {
  const normalized = normalizeTypeName(typeName);
  if (!normalized) { return value; }
  const lowerType = normalized.toLowerCase().replace(/\s+/g, '');
  if (typeIsString(normalized)) { return toStrValue(value); }
  if (typeIsBoolean(normalized)) { return truthy(value); }
  if (lowerType === 'byte' || lowerType === 'integer' || lowerType === 'long' || lowerType === 'longlong' || lowerType === 'longptr') {
    return toIntegerValue(value);
  }
  if (lowerType === 'single' || lowerType === 'double' || lowerType === 'currency' || lowerType === 'decimal') {
    return toNumberValue(value);
  }
  return value;
}

function defaultValueForType(typeName: string | undefined): VbaValue {
  if (!typeName) { return undefined; }
  if (typeIsString(typeName)) { return ''; }
  if (typeIsBoolean(typeName)) { return false; }
  if (typeIsNumeric(typeName)) { return 0; }
  return undefined;
}

function vbaLikeToRegExp(pattern: string, caseInsensitive: boolean): RegExp {
  let regex = '^';
  let i = 0;
  while (i < pattern.length) {
    const ch = pattern[i]!;
    if (ch === '*') {
      regex += '.*';
      i += 1;
    } else if (ch === '?') {
      regex += '.';
      i += 1;
    } else if (ch === '#') {
      regex += '[0-9]';
      i += 1;
    } else if (ch === '[') {
      const close = pattern.indexOf(']', i + 1);
      if (close < 0) {
        regex += '\\[';
        i += 1;
      } else {
        let body = pattern.slice(i + 1, close);
        let negate = false;
        if (body.startsWith('!')) {
          negate = true;
          body = body.slice(1);
        }
        const safeBody = body.replace(/\\/g, '\\\\');
        regex += `[${negate ? '^' : ''}${safeBody}]`;
        i = close + 1;
      }
    } else {
      regex += escapeRegExp(ch);
      i += 1;
    }
  }
  regex += '$';
  return new RegExp(regex, caseInsensitive ? 'i' : '');
}

function compareStrings(a: string, b: string, compareText: boolean): number {
  if (compareText) {
    const left = a.toLowerCase();
    const right = b.toLowerCase();
    return left < right ? -1 : left > right ? 1 : 0;
  }
  return a < b ? -1 : a > b ? 1 : 0;
}

function compareOrdered(a: VbaValue, b: VbaValue, compareText: boolean): number | undefined {
  if (a === null || b === null || a === undefined && b === undefined) { return undefined; }
  if (a === undefined) { a = ''; }
  if (b === undefined) { b = ''; }
  if (typeof a === 'string' && typeof b === 'string') { return compareStrings(a, b, compareText); }
  if (typeof a === 'string' || typeof b === 'string') {
    const an = typeof a === 'string' ? parseNumericString(a) : toNumberValue(a);
    const bn = typeof b === 'string' ? parseNumericString(b) : toNumberValue(b);
    if (an !== undefined && bn !== undefined) { return an < bn ? -1 : an > bn ? 1 : 0; }
    if (typeof a === 'string' && typeof b === 'string') { return compareStrings(a, b, compareText); }
    const as = a === undefined ? '' : toStrValue(a);
    const bs = b === undefined ? '' : toStrValue(b);
    return compareStrings(as, bs, compareText);
  }
  const an = toNumberValue(a);
  const bn = toNumberValue(b);
  return an < bn ? -1 : an > bn ? 1 : 0;
}

function valuesEqual(a: VbaValue, b: VbaValue, compareText: boolean): boolean {
  if (a === null || b === null) { return a === b; }
  if (a === undefined && b === undefined) { return true; }
  if (typeof a === 'string' && typeof b === 'string') { return compareStrings(a, b, compareText) === 0; }
  if (typeof a === 'string' && b === undefined) { return compareText ? a.toLowerCase() === '' : a === ''; }
  if (typeof b === 'string' && a === undefined) { return compareText ? b.toLowerCase() === '' : b === ''; }
  if (typeof a === 'string' || typeof b === 'string') {
    const numericA = typeof a === 'string' ? parseNumericString(a) : (typeof a === 'number' || typeof a === 'boolean' ? toNumberValue(a) : undefined);
    const numericB = typeof b === 'string' ? parseNumericString(b) : (typeof b === 'number' || typeof b === 'boolean' ? toNumberValue(b) : undefined);
    if (numericA !== undefined && numericB !== undefined) { return numericA === numericB; }
    return false;
  }
  if (typeof a === 'boolean' || typeof b === 'boolean' || typeof a === 'number' || typeof b === 'number') {
    return toNumberValue(a) === toNumberValue(b);
  }
  return a === b;
}

// ---------------------------------------------------------------------------
// 词法分析与逻辑行
// ---------------------------------------------------------------------------

function lexLine(line: string, lineNumber: number): { tokens: Token[]; continues: boolean } {
  const tokens: Token[] = [];
  let i = 0;
  let continues = false;
  const n = line.length;

  while (i < n) {
    const ch = line[i]!;
    if (ch === ' ' || ch === '\t' || ch === '\u00a0' || ch === '\ufeff') {
      i += 1;
      continue;
    }
    if (ch === "'") { break; }

    // Rem 注释只在语句起始位置识别（行首或冒号后）。
    if ((ch === 'R' || ch === 'r') && /^rem(?![A-Za-z0-9_])/i.test(line.slice(i))) {
      const previous = tokens[tokens.length - 1];
      if (tokens.length === 0 || tokenIsOp(previous, ':')) { break; }
    }

    // 续行符 `_`：独立出现且后面只有空白/注释。
    if (ch === '_' && !/[A-Za-z0-9_$%&!#@^]/.test(line[i + 1] ?? '')) {
      const rest = line.slice(i + 1).trim();
      if (rest === '' || rest.startsWith("'")) {
        continues = true;
        break;
      }
    }

    const start = i;

    if (ch === '"') {
      i += 1;
      let value = '';
      let closed = false;
      while (i < n) {
        const current = line[i]!;
        if (current === '"') {
          if (line[i + 1] === '"') {
            value += '"';
            i += 2;
            continue;
          }
          i += 1;
          closed = true;
          break;
        }
        value += current;
        i += 1;
      }
      if (!closed) { continue; }
      tokens.push({ kind: 'string', text: line.slice(start, i), value, line: lineNumber, col: start + 1 });
      continue;
    }

    if (ch === '[') {
      const close = line.indexOf(']', i + 1);
      if (close > i + 1) {
        tokens.push({
          kind: 'ident',
          text: line.slice(i + 1, close),
          line: lineNumber,
          col: start + 1,
        });
        i = close + 1;
        continue;
      }
    }

    // 数字（十进制、&H/&O/&B 及类型后缀）
    const numericCandidate = /^(?:&[Hh][0-9A-Fa-f]+|&[Oo][0-7]+|&[Bb][01]+|\d+(?:\.\d*)?|\.\d+)(?:[eEdD][+-]?\d+)?[%&!#@^]?/;
    if (/[0-9]/.test(ch) || (ch === '.' && /[0-9]/.test(line[i + 1] ?? '')) || (ch === '&' && /[HhOoBb]/.test(line[i + 1] ?? ''))) {
      const match = numericCandidate.exec(line.slice(i));
      if (match) {
        const raw = match[0];
        let cleaned = raw.replace(/[%&!#@^]$/, '');
        let value = 0;
        if (/^&[Hh]/.test(cleaned)) {
          value = Number.parseInt(cleaned.slice(2), 16);
        } else if (/^&[Oo]/.test(cleaned)) {
          value = Number.parseInt(cleaned.slice(2), 8);
        } else if (/^&[Bb]/.test(cleaned)) {
          value = Number.parseInt(cleaned.slice(2), 2);
        } else {
          cleaned = cleaned.replace(/[dD]/, 'e');
          value = Number(cleaned);
        }
        if (Number.isFinite(value)) {
          tokens.push({ kind: 'number', text: raw, value, line: lineNumber, col: start + 1 });
          i += raw.length;
          continue;
        }
      }
    }

    // 标识符（含 Unicode 字母与类型后缀）
    if (/[\p{L}_]/u.test(ch)) {
      let j = i + 1;
      while (j < n && /[\p{L}\p{N}_]/u.test(line[j]!)) { j += 1; }
      const suffix = line[j];
      if (suffix && /[$%&!#@^]/.test(suffix) && !/[\p{L}\p{N}_]/u.test(line[j + 1] ?? '')) {
        // 注意：`a&b` 中的 & 是连接运算符，不是类型后缀。
        if (!(suffix === '&' && /[A-Za-z0-9_]/.test(line[j + 1] ?? ''))) {
          j += 1;
        }
      }
      tokens.push({ kind: 'ident', text: line.slice(i, j), line: lineNumber, col: start + 1 });
      i = j;
      continue;
    }

    const two = line.slice(i, i + 2);
    if (two === '<=' || two === '>=' || two === '<>' || two === ':=') {
      tokens.push({ kind: 'op', text: two, line: lineNumber, col: start + 1 });
      i += 2;
      continue;
    }

    if ('+-*/\\^&=<>(),;:.#!?'.includes(ch)) {
      tokens.push({ kind: 'op', text: ch, line: lineNumber, col: start + 1 });
      i += 1;
      continue;
    }

    // 未识别字符：作为单个运算符吞掉，避免死循环。
    tokens.push({ kind: 'op', text: ch, line: lineNumber, col: start + 1 });
    i += 1;
  }

  return { tokens, continues };
}

function splitColonTokens(tokens: Token[]): Array<{ tokens: Token[]; colonAfter: boolean }> {
  const segments: Array<{ tokens: Token[]; colonAfter: boolean }> = [];
  let current: Token[] = [];
  let depth = 0;
  for (const token of tokens) {
    if (token.kind === 'op' && token.text === '(') { depth += 1; }
    else if (token.kind === 'op' && token.text === ')') { depth = Math.max(0, depth - 1); }
    if (token.kind === 'op' && token.text === ':' && depth === 0) {
      segments.push({ tokens: current, colonAfter: true });
      current = [];
      continue;
    }
    current.push(token);
  }
  if (current.length > 0) { segments.push({ tokens: current, colonAfter: false }); }
  return segments;
}

function findTopLevelIndex(tokens: Token[], predicate: (token: Token, index: number) => boolean, from = 0, to = tokens.length): number {
  let depth = 0;
  for (let i = from; i < to; i += 1) {
    const token = tokens[i]!;
    if (token.kind === 'op' && token.text === '(') { depth += 1; }
    else if (token.kind === 'op' && token.text === ')') { depth = Math.max(0, depth - 1); }
    if (depth === 0 && predicate(token, i)) { return i; }
  }
  return -1;
}

function findTopLevelWord(tokens: Token[], word: string, from = 0, to = tokens.length): number {
  return findTopLevelIndex(tokens, token => tokenIsWord(token, word), from, to);
}

function findTopLevelOperator(tokens: Token[], op: string, from = 0, to = tokens.length): number {
  return findTopLevelIndex(tokens, token => tokenIsOp(token, op), from, to);
}

function splitTopLevel(tokens: Token[], separator: (token: Token) => boolean): Token[][] {
  const parts: Token[][] = [];
  let current: Token[] = [];
  let depth = 0;
  for (const token of tokens) {
    if (token.kind === 'op' && token.text === '(') { depth += 1; }
    else if (token.kind === 'op' && token.text === ')') { depth = Math.max(0, depth - 1); }
    if (depth === 0 && separator(token)) {
      parts.push(current);
      current = [];
      continue;
    }
    current.push(token);
  }
  parts.push(current);
  return parts;
}

function splitCommaTopLevel(tokens: Token[]): Token[][] {
  return splitTopLevel(tokens, token => tokenIsOp(token, ','));
}

function buildRawStatements(lines: string[], lineOffset: number): RawStatement[] {
  const logicalLines: Array<{ tokens: Token[]; startLine: number; endLine: number }> = [];
  let pending: Token[] = [];
  let pendingStart = 0;
  let pendingEnd = 0;

  const flush = (): void => {
    if (pending.length === 0) { return; }
    logicalLines.push({ tokens: pending, startLine: pendingStart, endLine: pendingEnd });
    pending = [];
  };

  for (let i = 0; i < lines.length; i += 1) {
    const lineNumber = i + 1 + lineOffset;
    const { tokens, continues } = lexLine(lines[i] ?? '', lineNumber);
    if (tokens.length > 0) {
      if (pending.length === 0) { pendingStart = tokens[0]!.line; }
      pending.push(...tokens);
      pendingEnd = tokens[tokens.length - 1]!.line;
    }
    if (!continues) { flush(); }
  }
  flush();

  const statements: RawStatement[] = [];
  for (const logical of logicalLines) {
    const segments = splitColonTokens(logical.tokens);
    let i = 0;
    while (i < segments.length) {
      const segment = segments[i]!;
      const tokens = segment.tokens;
      if (tokens.length === 0) { i += 1; continue; }
      // 行标签（`Label:`）跳过；`Foo` 后没有冒号则是普通调用语句。
      if (tokens.length === 1 && tokens[0]!.kind === 'ident' && segment.colonAfter) {
        i += 1;
        continue;
      }
      const first = firstWord(tokens);
      if (first === 'if') {
        const thenIdx = findTopLevelWord(tokens, 'then', 1);
        if (thenIdx > 0 && thenIdx < tokens.length - 1) {
          // 单行 If：把同一逻辑行剩余冒号段并入 Then/Else 分支。
          const merged = [...tokens];
          let endLine = tokens[tokens.length - 1]!.line;
          let j = i + 1;
          while (j < segments.length) {
            const nextTokens = segments[j]!.tokens;
            if (nextTokens.length > 0) {
              const colonLine = endLine;
              merged.push({ kind: 'op', text: ':', line: colonLine, col: 0 });
              merged.push(...nextTokens);
              endLine = nextTokens[nextTokens.length - 1]!.line;
            }
            j += 1;
          }
          statements.push({ tokens: merged, line: merged[0]!.line, endLine });
          i = segments.length;
          continue;
        }
      }
      statements.push({
        tokens,
        line: tokens[0]!.line,
        endLine: tokens[tokens.length - 1]!.line,
      });
      i += 1;
    }
  }
  return statements;
}

// ---------------------------------------------------------------------------
// 表达式解析
// ---------------------------------------------------------------------------

function parseExpressionTokens(tokens: Token[]): Expr {
  if (tokens.length === 0) {
    return { kind: 'literal', value: undefined };
  }
  const parser = new ExprParser(tokens);
  const expr = parser.parse();
  if (!parser.atEnd()) {
    const next = parser.peek();
    throw new VbaRuntimeError(`Invalid expression near "${next?.text ?? ''}"`, next?.line);
  }
  return expr;
}

class ExprParser {
  private position = 0;

  constructor(private readonly tokens: Token[]) {}

  atEnd(): boolean {
    return this.position >= this.tokens.length;
  }

  peek(offset = 0): Token | undefined {
    return this.tokens[this.position + offset];
  }

  private consume(): Token | undefined {
    const token = this.tokens[this.position];
    this.position += 1;
    return token;
  }

  private peekWord(): string {
    const token = this.peek();
    return token && token.kind === 'ident' ? lower(token.text) : '';
  }

  private peekOp(): string {
    const token = this.peek();
    return token && token.kind === 'op' ? token.text : '';
  }

  parse(): Expr {
    return this.parseImp();
  }

  private parseImp(): Expr {
    let left = this.parseEqv();
    while (this.peekWord() === 'imp') {
      this.consume();
      left = { kind: 'binary', op: 'imp', left, right: this.parseEqv() };
    }
    return left;
  }

  private parseEqv(): Expr {
    let left = this.parseXor();
    while (this.peekWord() === 'eqv') {
      this.consume();
      left = { kind: 'binary', op: 'eqv', left, right: this.parseXor() };
    }
    return left;
  }

  private parseXor(): Expr {
    let left = this.parseOr();
    while (this.peekWord() === 'xor') {
      this.consume();
      left = { kind: 'binary', op: 'xor', left, right: this.parseOr() };
    }
    return left;
  }

  private parseOr(): Expr {
    let left = this.parseAnd();
    while (this.peekWord() === 'or') {
      this.consume();
      left = { kind: 'binary', op: 'or', left, right: this.parseAnd() };
    }
    return left;
  }

  private parseAnd(): Expr {
    let left = this.parseNot();
    while (this.peekWord() === 'and') {
      this.consume();
      left = { kind: 'binary', op: 'and', left, right: this.parseNot() };
    }
    return left;
  }

  private parseNot(): Expr {
    if (this.peekWord() === 'not') {
      this.consume();
      return { kind: 'not', operand: this.parseNot() };
    }
    return this.parseComparison();
  }

  private parseComparison(): Expr {
    let left = this.parseConcat();
    for (;;) {
      const op = this.peekOp();
      const word = this.peekWord();
      if (op === '=' || op === '<>' || op === '<' || op === '<=' || op === '>' || op === '>=') {
        this.consume();
        left = { kind: 'binary', op, left, right: this.parseConcat() };
      } else if (word === 'like' || word === 'is') {
        this.consume();
        left = { kind: 'binary', op: word, left, right: this.parseConcat() };
      } else {
        return left;
      }
    }
  }

  private parseConcat(): Expr {
    let left = this.parseAdd();
    while (this.peekOp() === '&') {
      this.consume();
      left = { kind: 'binary', op: '&', left, right: this.parseAdd() };
    }
    return left;
  }

  private parseAdd(): Expr {
    let left = this.parseMod();
    for (;;) {
      const op = this.peekOp();
      if (op !== '+' && op !== '-') { return left; }
      this.consume();
      left = { kind: 'binary', op, left, right: this.parseMod() };
    }
  }

  private parseMod(): Expr {
    let left = this.parseIntDiv();
    while (this.peekWord() === 'mod') {
      this.consume();
      left = { kind: 'binary', op: 'mod', left, right: this.parseIntDiv() };
    }
    return left;
  }

  private parseIntDiv(): Expr {
    let left = this.parseMul();
    while (this.peekOp() === '\\') {
      this.consume();
      left = { kind: 'binary', op: '\\', left, right: this.parseMul() };
    }
    return left;
  }

  private parseMul(): Expr {
    let left = this.parseUnary();
    for (;;) {
      const op = this.peekOp();
      if (op !== '*' && op !== '/') { return left; }
      this.consume();
      left = { kind: 'binary', op, left, right: this.parseUnary() };
    }
  }

  private parseUnary(): Expr {
    const op = this.peekOp();
    if (op === '-' || op === '+') {
      this.consume();
      return { kind: 'unary', op, operand: this.parseUnary() };
    }
    return this.parsePower();
  }

  private parsePower(): Expr {
    let left = this.parsePrimary();
    if (this.peekOp() === '^') {
      this.consume();
      left = { kind: 'binary', op: '^', left, right: this.parseUnary() };
    }
    return left;
  }

  private parsePrimary(): Expr {
    const token = this.peek();
    if (!token) {
      throw new VbaRuntimeError('Expression expected');
    }
    if (token.kind === 'op' && token.text === '(') {
      this.consume();
      const inner = this.parseImp();
      if (this.peekOp() !== ')') {
        throw new VbaRuntimeError('Missing closing parenthesis', token.line);
      }
      this.consume();
      return inner;
    }
    if (token.kind === 'number') {
      this.consume();
      return { kind: 'literal', value: typeof token.value === 'number' ? token.value : 0 };
    }
    if (token.kind === 'string') {
      this.consume();
      return { kind: 'literal', value: String(token.value ?? '') };
    }
    if (token.kind === 'ident') {
      const word = lower(token.text);
      if (word === 'true') { this.consume(); return { kind: 'literal', value: true }; }
      if (word === 'false') { this.consume(); return { kind: 'literal', value: false }; }
      if (word === 'empty') { this.consume(); return { kind: 'literal', value: undefined }; }
      if (word === 'nothing' || word === 'null') { this.consume(); return { kind: 'literal', value: null }; }
      this.consume();
      let fullName = token.text;
      const memberParts: string[] = [];
      while (this.peekOp() === '.' && this.peek(1)?.kind === 'ident') {
        this.consume();
        const part = this.consume()!.text;
        memberParts.push(part);
        fullName += `.${part}`;
      }
      let expr: Expr;
      if (this.peekOp() === '(') {
        this.consume();
        const args: CallArg[] = [];
        if (this.peekOp() !== ')') {
          let guard = 0;
          while (this.peek() && guard < 10000) {
            guard += 1;
            if (this.peekOp() === ',') {
              args.push({ expr: { kind: 'literal', value: undefined }, omitted: true });
              this.consume();
              continue;
            }
            let argName: string | undefined;
            if (this.peek()?.kind === 'ident' && this.peek(1)?.kind === 'op' && this.peek(1)?.text === ':=') {
              argName = this.consume()!.text;
              this.consume();
            }
            if (this.peekOp() === ',' || this.peekOp() === ')') {
              args.push({ name: argName, expr: { kind: 'literal', value: undefined }, omitted: true });
            } else {
              args.push({ name: argName, expr: this.parseImp() });
            }
            if (this.peekOp() === ',') {
              this.consume();
              if (this.peekOp() === ')') { break; }
              continue;
            }
            break;
          }
        }
        if (this.peekOp() !== ')') {
          throw new VbaRuntimeError('Missing closing parenthesis in argument list', token.line);
        }
        this.consume();
        expr = { kind: 'call', name: fullName, args, line: token.line };
      } else if (memberParts.length > 0) {
        let object: Expr = { kind: 'var', name: token.text, line: token.line };
        for (const part of memberParts) {
          object = { kind: 'member', object, name: part, line: token.line };
        }
        expr = object;
      } else {
        expr = { kind: 'var', name: token.text, line: token.line };
      }
      return expr;
    }
    throw new VbaRuntimeError(`Unexpected token "${token.text}"`, token.line);
  }
}

// ---------------------------------------------------------------------------
// 声明解析与模块/语句解析
// ---------------------------------------------------------------------------

function typeTokensToString(tokens: Token[]): string | undefined {
  if (tokens.length === 0) { return undefined; }
  const parts: string[] = [];
  for (const token of tokens) {
    if (token.kind === 'op' && token.text === '=') { break; }
    parts.push(token.text);
  }
  const result = parts.join(' ').trim();
  return result || undefined;
}

function parseDimBounds(tokens: Token[]): DimBound[] {
  const bounds: DimBound[] = [];
  for (const part of splitCommaTopLevel(tokens)) {
    if (part.length === 0) { continue; }
    const toIdx = findTopLevelWord(part, 'to');
    if (toIdx >= 0) {
      bounds.push({
        lower: parseExpressionTokens(part.slice(0, toIdx)),
        upper: parseExpressionTokens(part.slice(toIdx + 1)),
      });
    } else {
      bounds.push({ upper: parseExpressionTokens(part) });
    }
  }
  return bounds;
}

function matchingParen(tokens: Token[], openIndex: number): number {
  let depth = 0;
  for (let i = openIndex; i < tokens.length; i += 1) {
    const token = tokens[i]!;
    if (token.kind === 'op' && token.text === '(') { depth += 1; }
    else if (token.kind === 'op' && token.text === ')') {
      depth -= 1;
      if (depth === 0) { return i; }
    }
  }
  return -1;
}

function parseVarDeclarations(tokens: Token[]): VarDecl[] {
  const decls: VarDecl[] = [];
  for (const part of splitCommaTopLevel(tokens)) {
    if (part.length === 0) { continue; }
    let index = 0;
    const first = part[index];
    if (!first || first.kind !== 'ident') { continue; }
    const name = first.text;
    index += 1;
    let dims: DimBound[] | undefined;
    if (tokenIsOp(part[index], '(')) {
      const close = matchingParen(part, index);
      if (close > index) {
        dims = parseDimBounds(part.slice(index + 1, close));
        index = close + 1;
      }
    }
    let typeName: string | undefined;
    if (tokenIsWord(part[index], 'as')) {
      index += 1;
      const typeStart = index;
      while (index < part.length && !tokenIsOp(part[index], '=')) { index += 1; }
      typeName = typeTokensToString(part.slice(typeStart, index));
    }
    let init: Expr | undefined;
    if (tokenIsOp(part[index], '=')) {
      init = parseExpressionTokens(part.slice(index + 1));
    }
    decls.push({ name, typeName, dims, init });
  }
  return decls;
}

function parseConstDeclarations(tokens: Token[]): ConstDecl[] {
  const decls: ConstDecl[] = [];
  for (const part of splitCommaTopLevel(tokens)) {
    if (part.length === 0) { continue; }
    let index = 0;
    const first = part[index];
    if (!first || first.kind !== 'ident') { continue; }
    const name = first.text;
    index += 1;
    let typeName: string | undefined;
    if (tokenIsWord(part[index], 'as')) {
      index += 1;
      const typeStart = index;
      while (index < part.length && !tokenIsOp(part[index], '=')) { index += 1; }
      typeName = typeTokensToString(part.slice(typeStart, index));
    }
    if (!tokenIsOp(part[index], '=')) { continue; }
    const value = parseExpressionTokens(part.slice(index + 1));
    decls.push({ name, typeName, value });
  }
  return decls;
}

function parseParams(tokens: Token[]): Param[] {
  const params: Param[] = [];
  for (const part of splitCommaTopLevel(tokens)) {
    if (part.length === 0) { continue; }
    let index = 0;
    let optional = false;
    let byVal = false;
    let byRef = false;
    let paramArray = false;
    while (index < part.length && part[index]?.kind === 'ident') {
      const word = lower(part[index]!.text);
      if (word === 'optional') { optional = true; index += 1; continue; }
      if (word === 'byval') { byVal = true; index += 1; continue; }
      if (word === 'byref') { byRef = true; index += 1; continue; }
      if (word === 'paramarray') { paramArray = true; index += 1; continue; }
      break;
    }
    const nameToken = part[index];
    if (!nameToken || nameToken.kind !== 'ident') { continue; }
    const name = nameToken.text;
    index += 1;
    // 数组参数 `arr()` 或 `arr`
    if (tokenIsOp(part[index], '(') && tokenIsOp(part[index + 1], ')')) { index += 2; }
    let typeName: string | undefined;
    if (tokenIsWord(part[index], 'as')) {
      index += 1;
      const typeStart = index;
      while (index < part.length && !tokenIsOp(part[index], '=')) { index += 1; }
      typeName = typeTokensToString(part.slice(typeStart, index));
    }
    let defaultValue: Expr | undefined;
    if (tokenIsOp(part[index], '=')) {
      defaultValue = parseExpressionTokens(part.slice(index + 1));
    }
    params.push({
      name,
      byRef: byRef || (!byVal && !paramArray) || paramArray,
      optional,
      paramArray,
      typeName,
      defaultValue,
    });
  }
  return params;
}

function parseProcedureHeader(tokens: Token[]): { name: string; kind: ProcedureKind; params: Param[]; returnType?: string } | undefined {
  let index = 0;
  while (index < tokens.length && tokens[index]?.kind === 'ident' && ['public', 'private', 'friend', 'static'].includes(lower(tokens[index]!.text))) {
    index += 1;
  }
  const keywordToken = tokens[index];
  if (!keywordToken || keywordToken.kind !== 'ident') { return undefined; }
  const keyword = lower(keywordToken.text);
  if (keyword !== 'sub' && keyword !== 'function' && keyword !== 'property') { return undefined; }
  index += 1;
  let kind: ProcedureKind;
  if (keyword === 'sub') {
    kind = 'sub';
  } else if (keyword === 'function') {
    kind = 'function';
  } else {
    const propKind = lower(tokens[index]?.text);
    if (propKind === 'get') { kind = 'propertyGet'; }
    else if (propKind === 'let') { kind = 'propertyLet'; }
    else if (propKind === 'set') { kind = 'propertySet'; }
    else { kind = 'propertyGet'; }
    index += 1;
  }
  const nameToken = tokens[index];
  if (!nameToken || nameToken.kind !== 'ident') { return undefined; }
  const name = nameToken.text;
  index += 1;
  let params: Param[] = [];
  if (tokenIsOp(tokens[index], '(')) {
    const close = matchingParen(tokens, index);
    if (close < 0) { return undefined; }
    params = parseParams(tokens.slice(index + 1, close));
    index = close + 1;
  }
  let returnType: string | undefined;
  if (tokenIsWord(tokens[index], 'as')) {
    returnType = typeTokensToString(tokens.slice(index + 1));
  }
  return { name, kind, params, returnType };
}

class ModuleParser {
  private readonly cursor = { i: 0 };

  constructor(private readonly module: ModuleRuntime, private readonly raws: RawStatement[]) {}

  parse(): void {
    while (this.cursor.i < this.raws.length) {
      const raw = this.raws[this.cursor.i]!;
      const tokens = raw.tokens;
      const first = firstWord(tokens);
      const rawFirstText = tokens[0]?.text ?? '';

      if (rawFirstText.startsWith('#')) {
        this.cursor.i += 1;
        continue;
      }
      if (first === 'option') {
        this.parseOption(tokens);
        this.cursor.i += 1;
        continue;
      }
      if (first === 'attribute' || first === 'version' || first === 'begin' || first === 'end' || first === 'implements' || first === 'declare') {
        this.cursor.i += 1;
        continue;
      }
      if (first === 'type' || first === 'enum') {
        this.skipBlock(first === 'type' ? 'type' : 'enum');
        continue;
      }
      const header = parseProcedureHeader(tokens);
      if (header) {
        this.cursor.i += 1;
        const body = this.parseBlock(raw => this.isProcedureEnd(raw));
        let endLine = raw.line;
        if (this.cursor.i < this.raws.length) {
          endLine = this.raws[this.cursor.i]!.line;
          this.cursor.i += 1;
        }
        const procedure: Procedure = {
          name: header.name,
          kind: header.kind,
          params: header.params,
          returnType: header.returnType,
          body,
          startLine: raw.line,
          endLine,
          module: this.module,
        };
        const key = lower(header.name);
        const existing = this.module.procedures.get(key);
        if (!existing || header.kind === 'propertyGet' || existing.kind !== 'propertyGet') {
          this.module.procedures.set(key, procedure);
        }
        continue;
      }

      // 模块级变量/常量声明
      if (first === 'dim' || first === 'global' || first === 'public' || first === 'private' || first === 'friend' || first === 'static') {
        let rest = tokens.slice(1);
        if (tokenIsWord(rest[0], 'const')) {
          const decls = parseConstDeclarations(rest.slice(1));
          for (const decl of decls) {
            this.module.globalDecls.push({ name: decl.name, typeName: decl.typeName, isConst: true, init: decl.value });
          }
        } else if (tokens[1]?.kind !== 'ident' || !['sub', 'function', 'property', 'type', 'enum', 'declare', 'event', 'implements'].includes(lower(tokens[1]!.text))) {
          const decls = parseVarDeclarations(rest);
          for (const decl of decls) {
            this.module.globalDecls.push({ name: decl.name, typeName: decl.typeName, dims: decl.dims, isConst: false, init: decl.init });
          }
        }
        this.cursor.i += 1;
        continue;
      }
      if (first === 'const') {
        const decls = parseConstDeclarations(tokens.slice(1));
        for (const decl of decls) {
          this.module.globalDecls.push({ name: decl.name, typeName: decl.typeName, isConst: true, init: decl.value });
        }
        this.cursor.i += 1;
        continue;
      }
      // 其他模块级语句（DefInt、Event 等）忽略。
      this.cursor.i += 1;
    }
  }

  private parseOption(tokens: Token[]): void {
    const second = lower(tokens[1]?.text);
    if (second === 'explicit') {
      this.module.options.explicit = true;
    } else if (second === 'compare' && lower(tokens[2]?.text) === 'text') {
      this.module.options.compareText = true;
    } else if (second === 'base' && tokens[2]?.value !== undefined) {
      const base = Number(tokens[2]!.value);
      if (base === 1) { this.module.options.base = 1; }
    }
  }

  private skipBlock(kind: 'type' | 'enum'): void {
    this.cursor.i += 1;
    while (this.cursor.i < this.raws.length) {
      const raw = this.raws[this.cursor.i]!;
      const first = firstWord(raw.tokens);
      const second = firstWord(raw.tokens.slice(1));
      this.cursor.i += 1;
      if (first === 'end' && second === kind) { return; }
    }
  }

  private isProcedureEnd(raw: RawStatement): boolean {
    const first = firstWord(raw.tokens);
    const second = firstWord(raw.tokens.slice(1));
    return first === 'end' && (second === 'sub' || second === 'function' || second === 'property');
  }

  private isIfStop(raw: RawStatement): boolean {
    const first = firstWord(raw.tokens);
    if (first === 'elseif') { return true; }
    if (first === 'else') { return true; }
    return first === 'end' && firstWord(raw.tokens.slice(1)) === 'if';
  }

  private parseBlock(stop: (raw: RawStatement) => boolean): Stmt[] {
    const body: Stmt[] = [];
    while (this.cursor.i < this.raws.length) {
      const raw = this.raws[this.cursor.i]!;
      if (stop(raw)) { break; }
      const before = this.cursor.i;
      const stmt = this.parseStatement(raw);
      if (stmt) { body.push(stmt); }
      if (this.cursor.i === before) { this.cursor.i += 1; }
    }
    return body;
  }

  private parseStatement(raw: RawStatement): Stmt | undefined {
    const tokens = raw.tokens;
    const first = firstWord(tokens);
    const line = raw.line;
    const endLine = raw.endLine;

    if (tokens[0]?.text.startsWith('#')) {
      this.cursor.i += 1;
      return undefined;
    }

    if (first === 'if') {
      return this.parseIf(raw);
    }
    if (first === 'for') {
      return this.parseFor(raw);
    }
    if (first === 'do') {
      this.cursor.i += 1;
      const pre = this.parseLoopCondition(tokens.slice(1));
      const body = this.parseBlock(r => firstWord(r.tokens) === 'loop');
      let post: { until: boolean; cond: Expr } | undefined;
      if (this.cursor.i < this.raws.length && firstWord(this.raws[this.cursor.i]!.tokens) === 'loop') {
        const loopTokens = this.raws[this.cursor.i]!.tokens;
        post = this.parseLoopCondition(loopTokens.slice(1));
        this.cursor.i += 1;
      }
      return { kind: 'do', pre, post, body, line, endLine };
    }
    if (first === 'while') {
      this.cursor.i += 1;
      const cond = parseExpressionTokens(tokens.slice(1));
      const body = this.parseBlock(r => firstWord(r.tokens) === 'wend');
      if (this.cursor.i < this.raws.length && firstWord(this.raws[this.cursor.i]!.tokens) === 'wend') {
        this.cursor.i += 1;
      }
      return { kind: 'while', cond, body, line, endLine };
    }
    if (first === 'select') {
      return this.parseSelect(raw);
    }
    if (first === 'exit') {
      this.cursor.i += 1;
      const what = lower(tokens[1]?.text);
      let exitKind: ExitKind = 'sub';
      if (what === 'function') { exitKind = 'function'; }
      else if (what === 'property') { exitKind = 'property'; }
      else if (what === 'for') { exitKind = 'for'; }
      else if (what === 'do') { exitKind = 'do'; }
      else if (what === 'while') { exitKind = 'while'; }
      else if (what === 'sub') { exitKind = 'sub'; }
      return { kind: 'exit', what: exitKind, line, endLine };
    }
    if (first === 'dim' || first === 'static') {
      this.cursor.i += 1;
      const decls = parseVarDeclarations(tokens.slice(1));
      return { kind: 'dim', decls, line, endLine };
    }
    if (first === 'const') {
      this.cursor.i += 1;
      const decls = parseConstDeclarations(tokens.slice(1));
      return { kind: 'const', decls, line, endLine };
    }
    if (first === 'redim') {
      this.cursor.i += 1;
      const rest = tokens.slice(1);
      let preserve = false;
      if (tokenIsWord(rest[0], 'preserve')) {
        preserve = true;
        rest.shift();
      }
      const decls = parseVarDeclarations(rest);
      return { kind: 'redim', preserve, decls, line, endLine };
    }
    if (first === 'end' && tokens.length > 1) {
      // 未配对的 End Sub/End If 等：跳过。
      this.cursor.i += 1;
      return { kind: 'noop', line, endLine };
    }
    if (first === 'end') {
      this.cursor.i += 1;
      return { kind: 'end', line, endLine };
    }
    if (first === 'with') {
      // 未实现对象模型；跳过 With 块但保持解析不吞噬后续过程。
      this.cursor.i += 1;
      const body = this.parseBlock(r => firstWord(r.tokens) === 'end' && firstWord(r.tokens.slice(1)) === 'with');
      if (this.cursor.i < this.raws.length) { this.cursor.i += 1; }
      return { kind: 'unsupported', text: body.length ? 'With' : 'With', line, endLine };
    }
    if (first === 'debug' && tokenIsOp(tokens[1], '.') && tokenIsWord(tokens[2], 'print')) {
      this.cursor.i += 1;
      const parts = parsePrintParts(tokens.slice(3));
      return { kind: 'print', parts, line, endLine };
    }
    if (first === 'call') {
      this.cursor.i += 1;
      const call = parseCallStatementTokens(tokens.slice(1), line, endLine);
      if (!call) {
        return { kind: 'unsupported', text: 'Call', line, endLine };
      }
      return call;
    }
    if (first === 'on' || first === 'resume' || first === 'goto' || first === 'gosub' || first === 'erase' || first === 'randomize'
      || first === 'close' || first === 'open' || first === 'print' || first === 'debug') {
      this.cursor.i += 1;
      return { kind: 'noop', line, endLine };
    }
    if (first === 'type' || first === 'enum') {
      this.skipNestedTypeBlock(first);
      return { kind: 'noop', line, endLine };
    }

    // Set/Let 赋值或普通赋值、调用语句。
    let effective = tokens;
    let isSet = false;
    if (first === 'set' && tokens.length > 1) {
      isSet = true;
      effective = tokens.slice(1);
    } else if (first === 'let' && tokens.length > 1) {
      effective = tokens.slice(1);
    }
    const eqIndex = findTopLevelIndex(effective, token => tokenIsOp(token, '='));
    if (eqIndex > 0) {
      const target = parseLValueTarget(effective.slice(0, eqIndex), line);
      if (target) {
        const value = parseExpressionTokens(effective.slice(eqIndex + 1));
        this.cursor.i += 1;
        return { kind: 'assign', target, value, isSet, line, endLine };
      }
      const text = effective.map(t => t.text).join(' ');
      this.cursor.i += 1;
      return { kind: 'unsupported', text, line, endLine };
    }
    const call = parseCallStatementTokens(effective, line, endLine);
    this.cursor.i += 1;
    if (call) { return call; }
    return { kind: 'unsupported', text: tokens.map(t => t.text).join(' '), line, endLine };
  }

  private skipNestedTypeBlock(kind: string): void {
    this.cursor.i += 1;
    while (this.cursor.i < this.raws.length) {
      const raw = this.raws[this.cursor.i]!;
      const first = firstWord(raw.tokens);
      const second = firstWord(raw.tokens.slice(1));
      this.cursor.i += 1;
      if (first === 'end' && second === kind) { return; }
    }
  }

  private parseLoopCondition(tokens: Token[]): { until: boolean; cond: Expr } | undefined {
    if (tokens.length === 0) { return undefined; }
    const first = firstWord(tokens);
    if (first === 'while') {
      return { until: false, cond: parseExpressionTokens(tokens.slice(1)) };
    }
    if (first === 'until') {
      return { until: true, cond: parseExpressionTokens(tokens.slice(1)) };
    }
    return undefined;
  }

  private parseIf(raw: RawStatement): Stmt {
    const tokens = raw.tokens;
    const thenIndex = findTopLevelWord(tokens, 'then', 1);
    if (thenIndex < 0) {
      this.cursor.i += 1;
      return { kind: 'unsupported', text: tokens.map(t => t.text).join(' '), line: raw.line, endLine: raw.endLine };
    }
    const cond = parseExpressionTokens(tokens.slice(1, thenIndex));
    if (thenIndex < tokens.length - 1) {
      // 单行 If
      const rest = tokens.slice(thenIndex + 1);
      const elseIndex = findTopLevelWord(rest, 'else');
      const thenTokens = elseIndex >= 0 ? rest.slice(0, elseIndex) : rest;
      const elseTokens = elseIndex >= 0 ? rest.slice(elseIndex + 1) : [];
      const thenStmts = parseInlineStatements(thenTokens, raw.line, raw.endLine);
      const elseStmts = elseTokens.length > 0 ? parseInlineStatements(elseTokens, raw.line, raw.endLine) : undefined;
      this.cursor.i += 1;
      return {
        kind: 'if',
        branches: [{ cond, body: thenStmts }],
        elseBody: elseStmts,
        line: raw.line,
        endLine: raw.endLine,
      };
    }

    this.cursor.i += 1;
    const branches: Array<{ cond: Expr; body: Stmt[] }> = [];
    let currentCond = cond;
    for (;;) {
      const body = this.parseBlock(r => this.isIfStop(r));
      branches.push({ cond: currentCond, body });
      if (this.cursor.i >= this.raws.length) { break; }
      const terminator = this.raws[this.cursor.i]!;
      const first = firstWord(terminator.tokens);
      if (first === 'elseif') {
        const elseifThen = findTopLevelWord(terminator.tokens, 'then', 1);
        currentCond = parseExpressionTokens(terminator.tokens.slice(1, elseifThen >= 0 ? elseifThen : undefined));
        this.cursor.i += 1;
        continue;
      }
      if (first === 'else') {
        this.cursor.i += 1;
        const elseBody = this.parseBlock(r => firstWord(r.tokens) === 'end' && firstWord(r.tokens.slice(1)) === 'if');
        if (this.cursor.i < this.raws.length) { this.cursor.i += 1; }
        return { kind: 'if', branches, elseBody, line: raw.line, endLine: raw.endLine };
      }
      if (first === 'end' && firstWord(terminator.tokens.slice(1)) === 'if') {
        this.cursor.i += 1;
      }
      break;
    }
    return { kind: 'if', branches, line: raw.line, endLine: raw.endLine };
  }

  private parseFor(raw: RawStatement): Stmt {
    const tokens = raw.tokens;
    this.cursor.i += 1;
    if (tokenIsWord(tokens[1], 'each')) {
      const varName = tokens[2]?.text ?? '';
      const inIndex = findTopLevelWord(tokens, 'in', 3);
      const collection = parseExpressionTokens(inIndex >= 0 ? tokens.slice(inIndex + 1) : []);
      const body = this.parseBlock(r => firstWord(r.tokens) === 'next');
      if (this.cursor.i < this.raws.length && firstWord(this.raws[this.cursor.i]!.tokens) === 'next') {
        this.cursor.i += 1;
      }
      return { kind: 'foreach', varName, collection, body, line: raw.line, endLine: raw.endLine };
    }
    const eqIndex = findTopLevelOperator(tokens, '=', 1);
    const varName = tokens[1]?.text ?? '';
    const toIndex = findTopLevelWord(tokens, 'to', eqIndex >= 0 ? eqIndex + 1 : 1);
    const stepIndex = toIndex >= 0 ? findTopLevelWord(tokens, 'step', toIndex + 1) : -1;
    const start = parseExpressionTokens(eqIndex >= 0 ? tokens.slice(eqIndex + 1, toIndex >= 0 ? toIndex : undefined) : []);
    const end = parseExpressionTokens(toIndex >= 0 ? tokens.slice(toIndex + 1, stepIndex >= 0 ? stepIndex : undefined) : []);
    const step = stepIndex >= 0 ? parseExpressionTokens(tokens.slice(stepIndex + 1)) : undefined;
    const body = this.parseBlock(r => firstWord(r.tokens) === 'next');
    if (this.cursor.i < this.raws.length && firstWord(this.raws[this.cursor.i]!.tokens) === 'next') {
      this.cursor.i += 1;
    }
    return { kind: 'for', varName, start, end, step, body, line: raw.line, endLine: raw.endLine };
  }

  private parseSelect(raw: RawStatement): Stmt {
    const tokens = raw.tokens;
    const expr = parseExpressionTokens(tokens.slice(2));
    this.cursor.i += 1;
    const cases: SelectCaseClause[] = [];
    while (this.cursor.i < this.raws.length) {
      const current = this.raws[this.cursor.i]!;
      const first = firstWord(current.tokens);
      const second = firstWord(current.tokens.slice(1));
      if (first === 'end' && second === 'select') {
        this.cursor.i += 1;
        break;
      }
      if (first !== 'case') {
        this.cursor.i += 1;
        continue;
      }
      let tests: 'else' | CaseTest[];
      const specTokens = current.tokens.slice(1);
      if (specTokens.length === 1 && tokenIsWord(specTokens[0], 'else')) {
        tests = 'else';
      } else {
        tests = [];
        for (const spec of splitCommaTopLevel(specTokens)) {
          if (spec.length === 0) { continue; }
          if (tokenIsWord(spec[0], 'is') && spec.length >= 2) {
            tests.push({ kind: 'is', op: spec[1]!.text, expr: parseExpressionTokens(spec.slice(2)) });
          } else {
            const toIdx = findTopLevelWord(spec, 'to');
            if (toIdx > 0 && toIdx < spec.length - 1) {
              tests.push({
                kind: 'range',
                from: parseExpressionTokens(spec.slice(0, toIdx)),
                to: parseExpressionTokens(spec.slice(toIdx + 1)),
              });
            } else {
              tests.push({ kind: 'value', expr: parseExpressionTokens(spec) });
            }
          }
        }
      }
      this.cursor.i += 1;
      const body = this.parseBlock(r => firstWord(r.tokens) === 'case' || (firstWord(r.tokens) === 'end' && firstWord(r.tokens.slice(1)) === 'select'));
      cases.push({ tests, body });
    }
    return { kind: 'select', expr, cases, line: raw.line, endLine: raw.endLine };
  }
}

function parseLValueTarget(tokens: Token[], line: number): LValueTarget | undefined {
  const first = tokens[0];
  if (!first || first.kind !== 'ident') { return undefined; }
  if (tokens.length === 1) { return { name: first.text, line }; }
  if (tokenIsOp(tokens[1], '(') && matchingParen(tokens, 1) === tokens.length - 1) {
    const inner = tokens.slice(2, tokens.length - 1);
    const indices: Expr[] = [];
    if (inner.length > 0) {
      for (const part of splitCommaTopLevel(inner)) {
        indices.push(parseExpressionTokens(part));
      }
    }
    return { name: first.text, indices, line };
  }
  return undefined;
}

function parseCallStatementTokens(tokens: Token[], line: number, endLine: number): Stmt | undefined {
  let index = 0;
  const first = tokens[index];
  if (!first || first.kind !== 'ident') { return undefined; }
  let name = first.text;
  index += 1;
  while (tokenIsOp(tokens[index], '.') && tokens[index + 1]?.kind === 'ident') {
    name += `.${tokens[index + 1]!.text}`;
    index += 2;
  }
  const rest = tokens.slice(index);
  let args: CallArg[] = [];
  if (rest.length === 0) {
    args = [];
  } else if (tokenIsOp(rest[0], '(')) {
    const close = matchingParen(rest, 0);
    if (close < 0) { return undefined; }
    const inner = rest.slice(1, close);
    if (inner.length > 0) {
      for (const part of splitCommaTopLevel(inner)) {
        if (part.length === 0) {
          args.push({ expr: { kind: 'literal', value: undefined }, omitted: true });
          continue;
        }
        let argTokens = part;
        let argName: string | undefined;
        if (part[0]?.kind === 'ident' && tokenIsOp(part[1], ':=')) {
          argName = part[0].text;
          argTokens = part.slice(2);
        }
        args.push({ name: argName, expr: parseExpressionTokens(argTokens) });
      }
    }
  } else {
    for (const part of splitCommaTopLevel(rest)) {
      if (part.length === 0) { continue; }
      let argTokens = part;
      let argName: string | undefined;
      if (part[0]?.kind === 'ident' && tokenIsOp(part[1], ':=')) {
        argName = part[0].text;
        argTokens = part.slice(2);
      }
      args.push({ name: argName, expr: parseExpressionTokens(argTokens) });
    }
  }
  return { kind: 'call', name, args, line, endLine };
}

function parsePrintParts(tokens: Token[]): PrintPart[] {
  const parts: PrintPart[] = [];
  let current: Token[] = [];
  let depth = 0;
  for (const token of tokens) {
    if (token.kind === 'op' && token.text === '(') { depth += 1; }
    else if (token.kind === 'op' && token.text === ')') { depth = Math.max(0, depth - 1); }
    if (depth === 0 && token.kind === 'op' && (token.text === ',' || token.text === ';')) {
      const expr = current.length > 0 ? parseExpressionTokens(current) : undefined;
      parts.push({ expr, sep: token.text });
      current = [];
      continue;
    }
    current.push(token);
  }
  if (current.length > 0) {
    parts.push({ expr: parseExpressionTokens(current) });
  }
  return parts;
}

function parseInlineStatements(tokens: Token[], line: number, endLine: number): Stmt[] {
  const segments = splitColonTokens(tokens);
  const statements: Stmt[] = [];
  for (const segment of segments) {
    const slice = segment.tokens;
    if (slice.length === 0) { continue; }
    const first = firstWord(slice);
    if (first === 'exit') {
      const what = lower(slice[1]?.text);
      const exitKind: ExitKind = what === 'function' ? 'function' : what === 'property' ? 'property' : what === 'for' ? 'for' : what === 'do' ? 'do' : 'sub';
      statements.push({ kind: 'exit', what: exitKind, line, endLine });
      continue;
    }
    if (first === 'debug' && tokenIsOp(slice[1], '.') && tokenIsWord(slice[2], 'print')) {
      statements.push({ kind: 'print', parts: parsePrintParts(slice.slice(3)), line, endLine });
      continue;
    }
    if (first === 'call') {
      const call = parseCallStatementTokens(slice.slice(1), line, endLine);
      if (call) { statements.push(call); }
      continue;
    }
    let effective = slice;
    let isSet = false;
    if (first === 'set' && slice.length > 1) {
      isSet = true;
      effective = slice.slice(1);
    } else if (first === 'let' && slice.length > 1) {
      effective = slice.slice(1);
    }
    const eqIndex = findTopLevelIndex(effective, token => tokenIsOp(token, '='));
    if (eqIndex > 0) {
      const target = parseLValueTarget(effective.slice(0, eqIndex), line);
      if (target) {
        statements.push({
          kind: 'assign',
          target,
          value: parseExpressionTokens(effective.slice(eqIndex + 1)),
          isSet,
          line,
          endLine,
        });
        continue;
      }
    }
    const call = parseCallStatementTokens(effective, line, endLine);
    if (call) { statements.push(call); }
  }
  return statements;
}

function createModuleRuntime(name: string, code: string, file?: string, kind?: string): ModuleRuntime {
  const lines = code.split(/\r\n|\n|\r/);
  const body = stripVbeHeaders(code);
  const bodyLines = body.split(/\r\n|\n|\r/);
  const offset = Math.max(0, lines.length - bodyLines.length);
  const raws = buildRawStatements(bodyLines, offset);
  const module: ModuleRuntime = {
    name,
    file,
    kind,
    options: { explicit: false, compareText: false, base: 0 },
    globals: new Map(),
    globalDecls: [],
    procedures: new Map(),
    aliases: new Set(),
    lineCount: lines.length,
  };
  const parser = new ModuleParser(module, raws);
  parser.parse();
  const aliases = new Set<string>();
  aliases.add(name.trim().toLowerCase());
  if (file) {
    const normalized = normalizePathLike(file);
    aliases.add(normalized);
    const base = normalizePathLike(pathBasename(file));
    aliases.add(base);
    aliases.add(normalizePathLike(stripExtension(pathBasename(file))));
  }
  for (const ext of ['.bas', '.cls', '.frm']) {
    aliases.add(`${name.trim().toLowerCase()}${ext}`);
  }
  module.aliases = aliases;
  return module;
}

export interface VbaProcedureRange {
  name: string;
  kind: ProcedureKind;
  startLine: number;
  endLine: number;
}

/** 列出代码中的过程范围（行号 1 基，包含 VBE 导出头造成的行偏移）。 */
export function listVbaProcedures(code: string): VbaProcedureRange[] {
  const module = createModuleRuntime('__probe__', code);
  return [...module.procedures.values()]
    .map(proc => ({ name: proc.name, kind: proc.kind, startLine: proc.startLine, endLine: proc.endLine }))
    .sort((a, b) => a.startLine - b.startLine);
}

/** 返回包含指定行（1 基，整篇文档行号）的过程名；找不到时返回 undefined。 */
export function findProcedureAtLine(code: string, line: number): string | undefined {
  let procedures: VbaProcedureRange[];
  try {
    procedures = listVbaProcedures(code);
  } catch {
    return undefined;
  }
  let found: VbaProcedureRange | undefined;
  for (const proc of procedures) {
    if (proc.startLine <= line && line <= proc.endLine) {
      if (!found || proc.startLine >= found.startLine) { found = proc; }
    }
  }
  if (found) { return found.name; }
  return undefined;
}

// ---------------------------------------------------------------------------
// 内建常量与函数
// ---------------------------------------------------------------------------

const BUILTIN_CONSTANTS: Record<string, VbaValue> = {
  vbcrlf: '\r\n',
  vbnewline: '\r\n',
  vbcr: '\r',
  vblf: '\n',
  vbtab: '\t',
  vbnullstring: '',
  vbnullchar: '\0',
  vbback: '\b',
  vbformfeed: '\f',
  vbverticaltab: '\v',
  vbobjecterror: -2147221504,
  vbempty: 0,
  vbnull: 1,
  vbinteger: 2,
  vblong: 3,
  vbsingle: 4,
  vbdouble: 5,
  vbcurrency: 6,
  vbdate: 7,
  vbstring: 8,
  vbobject: 9,
  vberror: 10,
  vbboolean: 11,
  vbvariant: 12,
  vbbinarycompare: 0,
  vbtextcompare: 1,
  vbokonly: 0,
  vbokcancel: 1,
  vbabortretryignore: 2,
  vbyesnocancel: 3,
  vbyesno: 4,
  vbretrycancel: 5,
  vbcancel: 2,
  vbyes: 6,
  vbno: 7,
  vbcritical: 16,
  vbquestion: 32,
  vbexclamation: 48,
  vbinformation: 64,
  vbdefaultbutton1: 0,
  vbdefaultbutton2: 256,
  vbdefaultbutton3: 512,
  vbok: 1,
  vbapplicationmodal: 0,
  vbsystemmodal: 4096,
};

const BUILTIN_FUNCTIONS = new Set([
  'array', 'ubound', 'lbound', 'split', 'join',
  'len', 'left', 'right', 'mid', 'instr', 'instrrev', 'replace', 'trim', 'ltrim', 'rtrim', 'ucase', 'lcase',
  'cstr', 'cint', 'clng', 'cdbl', 'csng', 'ccur', 'cbool', 'cbyte', 'cdate',
  'isnumeric', 'isempty', 'isnull', 'isarray', 'isobject', 'abs', 'round', 'int', 'fix', 'sgn', 'sqr',
  'format', 'msgbox', 'iif', 'chr', 'chr$', 'asc', 'val', 'str', 'space', 'string', 'typename',
  'now', 'date', 'time', 'timer', 'rnd', 'beep', 'doevents', 'randomize', 'inputbox',
]);

function builtinConstant(name: string): VbaValue | typeof NOT_FOUND {
  const key = lower(name);
  if (key in BUILTIN_CONSTANTS) { return BUILTIN_CONSTANTS[key]; }
  return NOT_FOUND;
}

function padToPrintZone(text: string): string {
  const nextZone = (Math.floor(text.length / 14) + 1) * 14;
  return text + ' '.repeat(Math.max(1, nextZone - text.length));
}

function formatNumberWithPattern(value: number, pattern: string): string {
  if (!pattern) { return formatNumber(value); }
  const lowerPattern = pattern.toLowerCase();
  if (lowerPattern === 'general number' || lowerPattern === 'general') { return formatNumber(value); }
  const percentCount = (pattern.match(/%/g) ?? []).length;
  let working = value * Math.pow(100, percentCount);
  const negative = working < 0;
  working = Math.abs(working);
  const dot = pattern.indexOf('.');
  const integerPattern = dot >= 0 ? pattern.slice(0, dot) : pattern;
  const fractionPattern = dot >= 0 ? pattern.slice(dot + 1) : '';
  const grouping = integerPattern.includes(',');
  const minIntegerDigits = (integerPattern.match(/0/g) ?? []).length;
  const fractionSlots = fractionPattern.replace(/[^0#]/g, '');
  const fixedFractionDigits = (fractionSlots.match(/0/g) ?? []).length;
  const maxFractionDigits = fractionSlots.length;
  const rounded = Math.round(working * Math.pow(10, maxFractionDigits)) / Math.pow(10, maxFractionDigits);
  let [intPartRaw, fracPartRaw = ''] = rounded.toFixed(maxFractionDigits).split('.');
  let intPart = intPartRaw ?? '';
  if (intPart === '0' && minIntegerDigits === 0 && (!fractionSlots.length || Number(fracPartRaw) === 0)) { intPart = ''; }
  while (intPart.length < minIntegerDigits) { intPart = `0${intPart}`; }
  if (grouping) {
    intPart = intPart.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  }
  let fractional = fracPartRaw;
  while (fractional.length > fixedFractionDigits && fractional.endsWith('0')) {
    fractional = fractional.slice(0, -1);
  }
  if (fractional.length < fixedFractionDigits) {
    fractional = fractional.padEnd(fixedFractionDigits, '0');
  }
  const prefix = pattern.match(/^[^0#.,%]*/)?.[0] ?? '';
  const suffix = pattern.match(/[^0#.,%]*$/)?.[0] ?? '';
  const percentSuffix = '%'.repeat(percentCount);
  const sign = negative ? '-' : '';
  const decimalPart = fractional.length > 0 ? `.${fractional}` : '';
  return `${sign}${prefix}${intPart}${decimalPart}${percentSuffix}${suffix}`;
}

// ---------------------------------------------------------------------------
// VbaRuntime
// ---------------------------------------------------------------------------

export class VbaRuntime {
  private readonly modules = new Map<string, ModuleRuntime>();
  private readonly breakpoints = new Map<string, Set<number>>();
  private readonly listeners = new Set<(event: VbaRuntimeEvent) => void>();
  private readonly refs = new Map<number, RefTarget>();
  private readonly framesById = new Map<number, Frame>();
  private readonly callStack: Frame[] = [];

  private nextId = 1;
  private nextRef = 1;
  private defaultModule?: ModuleRuntime;
  private immediateFrame?: Frame;

  private generator?: Generator<RuntimeYield, VbaValue, void>;
  private phase: 'idle' | 'running' | 'paused' | 'completed' = 'idle';
  private armed = false;
  private stepMode: 'none' | 'continue' | 'stepInto' | 'stepOver' | 'stepOut' = 'none';
  private stepDepth = 0;
  private stopOnEntryPending = false;
  private pauseRequested = false;
  private cancelRequested = false;
  private pendingException = false;
  private lastStop?: VbaExecutionStop;
  private errorFrames?: VbaStackFrame[];
  private immediateMode = false;

  constructor(options: VbaRuntimeOptions = {}) {
    if (options.modules) {
      for (const module of options.modules) { this.addModule(module.name, module.code, module); }
    }
  }

  // ---- 事件 ----

  onEvent(listener: (event: VbaRuntimeEvent) => void): { dispose(): void } {
    this.listeners.add(listener);
    return { dispose: () => { this.listeners.delete(listener); } };
  }

  private emitOutput(text: string, category: 'stdout' | 'stderr' = 'stdout'): void {
    const event: VbaRuntimeEvent = { type: 'output', text, category };
    for (const listener of [...this.listeners]) {
      try { listener(event); } catch { /* 监听器异常不影响执行 */ }
    }
  }

  // ---- 模块装载 ----

  addModules(modules: VbaModuleSource[]): VbaModuleInfo[] {
    return modules.map(module => this.addModule(module.name, module.code, module));
  }

  addModule(name: string, code: string, options: { file?: string; kind?: string } = {}): VbaModuleInfo {
    const effectiveName = name.trim() || 'Module1';
    const module = createModuleRuntime(effectiveName, code, options.file, options.kind);
    this.modules.set(lower(effectiveName), module);
    this.defaultModule ??= module;
    return {
      name: module.name,
      file: module.file,
      procedures: [...module.procedures.values()]
        .sort((a, b) => a.startLine - b.startLine)
        .map(proc => ({ name: proc.name, kind: proc.kind, startLine: proc.startLine, endLine: proc.endLine })),
    };
  }

  // ---- 断点 ----

  setBreakpoints(file: string, lines: number[]): VbaBreakpointInfo[] {
    const normalizedLines = [...new Set(lines.filter(line => Number.isFinite(line) && line >= 1).map(line => Math.floor(line)))].sort((a, b) => a - b);
    const key = normalizePathLike(file);
    if (normalizedLines.length === 0) {
      this.breakpoints.delete(key);
    } else {
      this.breakpoints.set(key, new Set(normalizedLines));
    }
    const module = this.findModuleForFile(file);
    return normalizedLines.map(line => ({
      line,
      verified: module !== undefined && this.moduleHasStatementAt(module, line),
    }));
  }

  private findModuleForFile(file: string): ModuleRuntime | undefined {
    const key = normalizePathLike(file);
    for (const module of this.modules.values()) {
      if (module.aliases.has(key)) { return module; }
    }
    return undefined;
  }

  private moduleHasStatementAt(module: ModuleRuntime, line: number): boolean {
    for (const proc of module.procedures.values()) {
      if (this.statementsContainLine(proc.body, line)) { return true; }
    }
    return false;
  }

  private statementsContainLine(stmts: Stmt[], line: number): boolean {
    for (const stmt of stmts) {
      if (line >= stmt.line && line <= stmt.endLine) { return true; }
      if (stmt.kind === 'if') {
        if (stmt.branches.some(branch => this.statementsContainLine(branch.body, line))) { return true; }
        if (stmt.elseBody && this.statementsContainLine(stmt.elseBody, line)) { return true; }
      } else if (stmt.kind === 'for' || stmt.kind === 'foreach' || stmt.kind === 'do' || stmt.kind === 'while') {
        if (this.statementsContainLine(stmt.body, line)) { return true; }
      } else if (stmt.kind === 'select') {
        if (stmt.cases.some(clause => this.statementsContainLine(clause.body, line))) { return true; }
      }
    }
    return false;
  }

  private hasBreakpoint(module: ModuleRuntime, stmt: Stmt): boolean {
    if (this.breakpoints.size === 0) { return false; }
    for (const [key, lines] of this.breakpoints) {
      if (!module.aliases.has(key)) { continue; }
      for (let line = stmt.line; line <= stmt.endLine; line += 1) {
        if (lines.has(line)) { return true; }
      }
    }
    return false;
  }

  // ---- 运行控制 ----

  getState(): 'idle' | 'running' | 'paused' | 'completed' {
    return this.phase;
  }

  isPaused(): boolean {
    return this.phase === 'paused';
  }

  getLastStop(): VbaExecutionStop | undefined {
    return this.lastStop;
  }

  beginStart(entryProc: string, stopOnEntry = false): void {
    this.resetForStart();
    const trimmed = entryProc.trim();
    const resolved = this.findProcedure(trimmed, this.defaultModule ?? [...this.modules.values()][0]);
    if (!resolved) {
      throw new VbaRuntimeError(`Procedure not found: ${entryProc}`);
    }
    this.defaultModule = resolved.module;
    this.initializeGlobals();
    this.phase = 'running';
    this.armed = true;
    this.stepMode = 'none';
    this.stepDepth = 0;
    this.stopOnEntryPending = stopOnEntry;
    this.generator = this.executeProcedure(resolved.proc, resolved.module, [], 0);
  }

  start(entryProc: string, stopOnEntry = false): VbaExecutionStop {
    this.beginStart(entryProc, stopOnEntry);
    this.lastStop = this.pump(Number.POSITIVE_INFINITY);
    return this.lastStop;
  }

  continue(): VbaExecutionStop {
    return this.resumeSync('continue');
  }

  stepOver(): VbaExecutionStop {
    return this.resumeSync('stepOver');
  }

  stepInto(): VbaExecutionStop {
    return this.resumeSync('stepInto');
  }

  stepOut(): VbaExecutionStop {
    return this.resumeSync('stepOut');
  }

  private resumeSync(kind: 'continue' | 'stepOver' | 'stepInto' | 'stepOut'): VbaExecutionStop {
    this.beginResume(kind);
    return this.pump(Number.POSITIVE_INFINITY);
  }

  /** 若暂停中，设置下一步的继续/单步模式。异步驱动时可先调用它，再分片调用 pump()。 */
  beginResume(kind: 'continue' | 'stepOver' | 'stepInto' | 'stepOut'): void {
    if (this.pendingException) {
      this.pendingException = false;
      this.phase = 'completed';
      return;
    }
    if (this.phase !== 'paused') { return; }
    this.stepMode = kind;
    this.stepDepth = this.callStack.length;
    this.armed = true;
    this.phase = 'running';
  }

  /**
   * 推进执行直到下一个停靠点、完成或达到 maxSteps 个语句让出点。
   * 返回 reason 'running' 表示预算耗尽但执行尚未结束，可继续调用 pump()。
   */
  pump(maxSteps = Number.POSITIVE_INFINITY): VbaExecutionStop {
    if (this.cancelRequested) {
      this.finishCancelled();
      return { reason: 'terminated' };
    }
    if (this.pendingException) {
      return this.lastStop ?? { reason: 'exception' };
    }
    if (!this.generator) {
      if (this.phase === 'paused' && this.lastStop) { return this.lastStop; }
      return { reason: 'completed' };
    }
    if (this.phase === 'paused' && !this.armed) {
      return this.lastStop ?? { reason: 'pause' };
    }
    if (this.phase === 'idle') { return { reason: 'completed' }; }
    this.phase = 'running';

    let processed = 0;
    for (;;) {
      if (this.cancelRequested) {
        this.finishCancelled();
        return { reason: 'terminated' };
      }
      let iter: IteratorResult<RuntimeYield, VbaValue>;
      try {
        iter = this.generator.next();
      } catch (error) {
        if (error instanceof VbaEndSignal) {
          return this.finishCompleted(undefined);
        }
        return this.handleRuntimeException(error);
      }
      if (iter.done) {
        return this.finishCompleted(iter.value);
      }
      const stop = this.shouldStopAt(iter.value);
      if (stop) {
        this.phase = 'paused';
        this.armed = false;
        this.stepMode = 'none';
        this.lastStop = stop;
        return stop;
      }
      processed += 1;
      if (processed >= maxSteps) {
        this.phase = 'running';
        return { reason: 'running' };
      }
    }
  }

  requestPause(): void {
    if (this.phase === 'running' && this.generator) {
      this.pauseRequested = true;
    }
  }

  /** 请求在下一个语句让出点暂停（下一次 pump 返回 reason: 'pause'）。 */
  pause(): void {
    this.requestPause();
  }

  cancel(): void {
    this.cancelRequested = true;
    this.pauseRequested = false;
    if (this.generator) {
      try { this.generator.return(undefined as unknown as VbaValue); } catch { /* ignore */ }
      this.generator = undefined;
    }
    this.callStack.length = 0;
    this.phase = 'completed';
    this.armed = false;
    this.pendingException = false;
    this.stepMode = 'none';
  }

  private finishCancelled(): void {
    this.cancelRequested = false;
    this.phase = 'completed';
    this.armed = false;
    this.generator = undefined;
    this.pendingException = false;
    this.lastStop = { reason: 'terminated' };
  }

  private finishCompleted(value: VbaValue): VbaExecutionStop {
    this.generator = undefined;
    this.phase = 'completed';
    this.armed = false;
    this.pendingException = false;
    this.stepMode = 'none';
    this.callStack.length = 0;
    const stop: VbaExecutionStop = {
      reason: 'completed',
      value: value === undefined ? undefined : formatDisplayValue(value, false),
    };
    this.lastStop = stop;
    return stop;
  }

  private handleRuntimeException(error: unknown): VbaExecutionStop {
    this.generator = undefined;
    this.callStack.length = 0;
    this.phase = 'paused';
    this.armed = false;
    this.pendingException = true;
    this.stepMode = 'none';
    const message = error instanceof Error ? error.message : String(error);
    this.emitOutput(`Error: ${message}\n`, 'stderr');
    const stop: VbaExecutionStop = {
      reason: 'exception',
      description: message,
      text: message,
      line: this.errorFrames?.[this.errorFrames.length - 1]?.line,
      file: this.errorFrames?.[this.errorFrames.length - 1]?.file,
      procedure: this.errorFrames?.[this.errorFrames.length - 1]?.procedure,
    };
    this.lastStop = stop;
    return stop;
  }

  private shouldStopAt(y: RuntimeYield): VbaExecutionStop | undefined {
    const { frame, stmt } = y;
    const make = (reason: VbaStopReason): VbaExecutionStop => ({
      reason,
      line: stmt.line,
      file: frame.module.file ?? frame.module.name,
      procedure: frame.proc.name,
      description: `${reason === 'breakpoint' ? 'Breakpoint' : reason === 'entry' ? 'Entry' : 'Paused'} at ${frame.module.name}.${frame.proc.name}:${stmt.line}`,
    });

    if (this.stopOnEntryPending) {
      this.stopOnEntryPending = false;
      return make('entry');
    }
    if (this.hasBreakpoint(frame.module, stmt)) {
      return make('breakpoint');
    }
    if (this.pauseRequested) {
      this.pauseRequested = false;
      return make('pause');
    }
    const depth = this.callStack.length;
    switch (this.stepMode) {
      case 'stepInto':
        return make('step');
      case 'stepOver':
        if (depth <= this.stepDepth) { return make('step'); }
        return undefined;
      case 'stepOut':
        if (depth < this.stepDepth) { return make('step'); }
        return undefined;
      default:
        return undefined;
    }
  }

  private resetForStart(): void {
    this.callStack.length = 0;
    this.framesById.clear();
    this.refs.clear();
    this.immediateFrame = undefined;
    this.generator = undefined;
    this.phase = 'idle';
    this.armed = false;
    this.stepMode = 'none';
    this.stepDepth = 0;
    this.stopOnEntryPending = false;
    this.pauseRequested = false;
    this.cancelRequested = false;
    this.pendingException = false;
    this.lastStop = undefined;
    this.errorFrames = undefined;
    this.immediateMode = false;
  }

  private initializeGlobals(): void {
    for (const module of this.modules.values()) {
      module.globals.clear();
    }
    for (const module of this.modules.values()) {
      const tempFrame: Frame = {
        id: -1,
        proc: {
          name: '__module__',
          kind: 'sub',
          params: [],
          body: [],
          startLine: 1,
          endLine: 1,
          module,
        },
        module,
        locals: new Map(),
        line: 1,
        endLine: 1,
      };
      for (const decl of module.globalDecls) {
        const key = lower(decl.name);
        let value: VbaValue;
        if (decl.dims) {
          value = this.runGeneratorSync(this.createArray(decl.dims, tempFrame, decl.typeName));
        } else if (decl.init) {
          try {
            value = this.runGeneratorSync(this.evalExpr(decl.init, tempFrame));
          } catch {
            value = defaultValueForType(decl.typeName);
          }
          value = coerceValue(value, decl.typeName);
        } else {
          value = defaultValueForType(decl.typeName);
        }
        module.globals.set(key, { name: decl.name, value, typeName: decl.typeName, isConst: decl.isConst });
      }
    }
  }

  // ---- 栈 / 作用域 / 变量 ----

  getStackTrace(): VbaStackFrame[] {
    if (this.callStack.length > 0) {
      return [...this.callStack].reverse().map(frame => ({
        id: frame.id,
        name: frame.proc.name,
        procedure: frame.proc.name,
        moduleName: frame.module.name,
        file: frame.module.file ?? frame.module.name,
        line: frame.line,
        column: 1,
      }));
    }
    if (this.errorFrames && this.errorFrames.length > 0) {
      return [...this.errorFrames].reverse();
    }
    return [];
  }

  private snapshotStack(): VbaStackFrame[] {
    return this.callStack.map(frame => ({
      id: frame.id,
      name: frame.proc.name,
      procedure: frame.proc.name,
      moduleName: frame.module.name,
      file: frame.module.file ?? frame.module.name,
      line: frame.line,
      column: 1,
    }));
  }

  getScopes(frameId: number): VbaScope[] {
    const frame = this.framesById.get(frameId);
    if (!frame) { return []; }
    return [
      {
        name: 'Locals',
        variablesReference: this.makeRef({ kind: 'scope', frameId, scope: 'locals' }),
        expensive: false,
        presentationHint: 'locals',
      },
      {
        name: 'Module',
        variablesReference: this.makeRef({ kind: 'scope', frameId, scope: 'module' }),
        expensive: false,
      },
    ];
  }

  getVariables(variablesReference: number): VbaVariable[] {
    const target = this.refs.get(variablesReference);
    if (!target) { return []; }
    if (target.kind === 'scope') {
      const frame = this.framesById.get(target.frameId);
      if (!frame) { return []; }
      const map = target.scope === 'locals' ? frame.locals : frame.module.globals;
      return [...map.values()].map(slot => this.variableFromSlot(slot));
    }
    if (target.kind === 'value') {
      const value = target.value;
      if (value instanceof VbaArray) {
        return value.items.map((item, index) => ({
          name: `[${index + value.lower}]`,
          value: formatDisplayValue(item, true),
          type: inferTypeName(item),
          variablesReference: this.valueRef(item),
        }));
      }
      return [];
    }
    return [];
  }

  private variableFromSlot(slot: Slot): VbaVariable {
    const result: VbaVariable = {
      name: slot.name,
      value: formatDisplayValue(slot.value, true),
      type: slot.typeName ?? inferTypeName(slot.value),
      variablesReference: this.valueRef(slot.value),
    };
    if (!slot.isConst) { result.evaluateName = slot.name; }
    return result;
  }

  private valueRef(value: VbaValue): number {
    if (value instanceof VbaArray && value.items.length > 0) {
      return this.makeRef({ kind: 'value', value });
    }
    return 0;
  }

  private makeRef(target: RefTarget): number {
    const id = this.nextRef;
    this.nextRef += 1;
    this.refs.set(id, target);
    return id;
  }

  setVariable(variablesReference: number, name: string, valueExpression: string): VbaVariable {
    const target = this.refs.get(variablesReference);
    if (!target) { throw new VbaRuntimeError('Unknown variable reference'); }
    let frame: Frame | undefined;
    if (target.kind === 'scope') {
      frame = this.framesById.get(target.frameId);
    } else {
      frame = this.resolveEvalFrame(undefined);
    }
    if (!frame) { throw new VbaRuntimeError('No active stack frame'); }
    const value = this.evaluateValueSync(valueExpression, frame);
    if (target.kind === 'scope') {
      const map = target.scope === 'locals' ? frame.locals : frame.module.globals;
      const key = lower(name);
      const slot = map.get(key);
      if (!slot) { throw new VbaRuntimeError(`Variable not found: ${name}`); }
      if (slot.isConst) { throw new VbaRuntimeError(`Cannot modify constant: ${name}`); }
      slot.value = coerceValue(value, slot.typeName);
      return this.variableFromSlot(slot);
    }
    if (target.value instanceof VbaArray) {
      const match = /^\[(-?\d+)\]$/.exec(name.trim());
      if (!match) { throw new VbaRuntimeError(`Invalid array element name: ${name}`); }
      const index = Number.parseInt(match[1]!, 10);
      target.value.set(index, value);
      return {
        name,
        value: formatDisplayValue(value, true),
        type: inferTypeName(value),
        variablesReference: this.valueRef(value),
      };
    }
    throw new VbaRuntimeError('Target is not modifiable');
  }

  // ---- Immediate Window / 表达式求值 ----

  evaluateImmediate(rawInput: string, frameId?: number): VbaImmediateResult {
    const frame = this.resolveEvalFrame(frameId);
    const input = rawInput.trim();
    if (!input) {
      return { result: '', type: 'Empty', variablesReference: 0, emittedOutput: false };
    }
    const lowerInput = input.toLowerCase();

    if (lowerInput === 'debug.print' || lowerInput.startsWith('debug.print ') || lowerInput.startsWith('debug.print\t')) {
      const rest = input.slice('debug.print'.length).trim();
      const parts = parsePrintParts(tokenizeSnippet(rest));
      const evaluated = this.runGeneratorSync(this.evalPrintParts(parts, frame));
      this.emitOutput(evaluated.text + (evaluated.newline ? '\n' : ''));
      return { result: evaluated.text, type: 'String', variablesReference: 0, emittedOutput: true };
    }
    if (lowerInput === 'print' || lowerInput.startsWith('print ') || lowerInput.startsWith('print\t')) {
      const rest = input.slice('print'.length).trim();
      const parts = parsePrintParts(tokenizeSnippet(rest));
      const evaluated = this.runGeneratorSync(this.evalPrintParts(parts, frame));
      this.emitOutput(evaluated.text + (evaluated.newline ? '\n' : ''));
      return { result: evaluated.text, type: 'String', variablesReference: 0, emittedOutput: true };
    }
    if (input.startsWith('?')) {
      const rest = input.slice(1).trim();
      if (!rest) {
        return { result: '', type: 'Empty', variablesReference: 0, emittedOutput: false };
      }
      const parts = parsePrintParts(tokenizeSnippet(rest));
      const evaluated = this.runGeneratorSync(this.evalPrintParts(parts, frame));
      return { result: evaluated.text, type: 'String', variablesReference: 0, emittedOutput: false };
    }

    const isSet = lowerInput === 'set' || lowerInput.startsWith('set ');
    const isCall = lowerInput === 'call' || lowerInput.startsWith('call ');
    if (isSet || isCall) {
      const tokens = tokenizeSnippet(input);
      const effective = isSet ? tokens.slice(1) : tokens;
      if (isCall) {
        const call = parseCallStatementTokens(effective.slice(1), 1, 1);
        if (!call) { throw new VbaRuntimeError(`Cannot evaluate Immediate command: ${rawInput}`); }
        this.runGeneratorSync(this.executeStatement(call, frame));
        return { result: '', type: 'Empty', variablesReference: 0, emittedOutput: false };
      }
      const eqIndex = findTopLevelIndex(effective, token => tokenIsOp(token, '='));
      if (eqIndex <= 0) { throw new VbaRuntimeError(`Cannot evaluate Immediate command: ${rawInput}`); }
      this.executeImmediateAssignment(effective.slice(0, eqIndex), effective.slice(eqIndex + 1), frame, isSet);
      return { result: '', type: 'Empty', variablesReference: 0, emittedOutput: false };
    }

    const tokens = tokenizeSnippet(input);
    const eqIndex = findTopLevelIndex(tokens, token => tokenIsOp(token, '='));
    if (eqIndex > 0) {
      const target = parseLValueTarget(tokens.slice(0, eqIndex), 1);
      if (target) {
        this.executeImmediateAssignment(tokens.slice(0, eqIndex), tokens.slice(eqIndex + 1), frame, false);
        return { result: '', type: 'Empty', variablesReference: 0, emittedOutput: false };
      }
    }

    // 优先按表达式求值（函数调用、内建函数、裸表达式）。
    try {
      const expr = parseExpressionTokens(tokens);
      if (expr.kind === 'call') {
        const slot = this.lookupSlot(frame, expr.name);
        const isArrayIndex = slot?.value instanceof VbaArray;
        if (!isArrayIndex && !this.isBuiltinName(expr.name)) {
          const resolved = this.findProcedure(expr.name, frame.module);
          if (resolved && resolved.proc.kind !== 'function' && resolved.proc.kind !== 'propertyGet') {
            const callStmt: Stmt = { kind: 'call', name: expr.name, args: expr.args, line: 1, endLine: 1 };
            this.runGeneratorSync(this.executeStatement(callStmt, frame));
            return { result: '', type: 'Empty', variablesReference: 0, emittedOutput: false };
          }
        }
      }
      const value = this.evaluateExprSync(expr, frame);
      return {
        result: formatDisplayValue(value, false),
        type: inferTypeName(value),
        variablesReference: this.valueRef(value),
        value,
        emittedOutput: false,
      };
    } catch (expressionError) {
      // 回退为无括号调用语句（例如 `Foo 1, 2`）。
      let callStmt: Stmt | undefined;
      try {
        callStmt = parseCallStatementTokens(tokens, 1, 1);
      } catch {
        callStmt = undefined;
      }
      if (callStmt) {
        this.runGeneratorSync(this.executeStatement(callStmt, frame));
        return { result: '', type: 'Empty', variablesReference: 0, emittedOutput: false };
      }
      throw expressionError instanceof Error ? expressionError : new Error(String(expressionError));
    }
  }

  evaluateExpression(expression: string, frameId?: number): VbaExpressionResult {
    const frame = this.resolveEvalFrame(frameId);
    let input = expression.trim();
    if (input.startsWith('?')) { input = input.slice(1).trim(); }
    if (!input) {
      return { result: '', type: 'Empty', variablesReference: 0 };
    }
    const tokens = tokenizeSnippet(input);
    const expr = parseExpressionTokens(tokens);
    const value = this.evaluateExprSync(expr, frame);
    return {
      result: formatDisplayValue(value, false),
      type: inferTypeName(value),
      variablesReference: this.valueRef(value),
      value,
    };
  }

  private executeImmediateAssignment(leftTokens: Token[], rightTokens: Token[], frame: Frame, isSet: boolean): void {
    const target = parseLValueTarget(leftTokens, 1);
    if (!target) { throw new VbaRuntimeError(`Unsupported assignment target: ${leftTokens.map(token => token.text).join(' ')}`); }
    const previous = this.immediateMode;
    this.immediateMode = true;
    try {
      const stmt: Stmt = {
        kind: 'assign',
        target,
        value: parseExpressionTokens(rightTokens),
        isSet,
        line: 1,
        endLine: 1,
      };
      this.runGeneratorSync(this.executeStatement(stmt, frame));
    } finally {
      this.immediateMode = previous;
    }
  }

  private evaluateValueSync(expression: string, frame: Frame): VbaValue {
    const tokens = tokenizeSnippet(expression);
    const expr = parseExpressionTokens(tokens);
    return this.evaluateExprSync(expr, frame);
  }

  private evaluateExprSync(expr: Expr, frame: Frame): VbaValue {
    return this.runGeneratorSync(this.evalExpr(expr, frame));
  }

  private resolveEvalFrame(frameId?: number): Frame {
    if (frameId !== undefined) {
      const byId = this.framesById.get(frameId);
      if (byId) { return byId; }
    }
    if (this.callStack.length > 0) {
      return this.callStack[this.callStack.length - 1]!;
    }
    if (this.errorFrames && this.errorFrames.length > 0) {
      for (const snapshot of this.errorFrames) {
        const frame = this.framesById.get(snapshot.id);
        if (frame) { return frame; }
      }
    }
    if (this.immediateFrame) { return this.immediateFrame; }
    const module = this.defaultModule ?? [...this.modules.values()][0];
    if (!module) { throw new VbaRuntimeError('No VBA module loaded'); }
    const frame: Frame = {
      id: this.nextId,
      proc: {
        name: '__immediate__',
        kind: 'sub',
        params: [],
        body: [],
        startLine: 1,
        endLine: 1,
        module,
      },
      module,
      locals: new Map(),
      line: 1,
      endLine: 1,
    };
    this.nextId += 1;
    this.immediateFrame = frame;
    this.framesById.set(frame.id, frame);
    return frame;
  }

  // ---- 解释器执行 ----

  private *executeProcedure(
    proc: Procedure,
    module: ModuleRuntime,
    args: EvaluatedArg[],
    callLine: number,
  ): Generator<RuntimeYield, VbaValue, void> {
    const frame: Frame = {
      id: this.nextId,
      proc,
      module,
      locals: new Map(),
      line: proc.startLine,
      endLine: proc.endLine,
    };
    this.nextId += 1;

    let argIndex = 0;
    for (const param of proc.params) {
      const key = lower(param.name);
      const provided = args[argIndex];
      argIndex += 1;
      let slot: Slot;
      if (provided && !provided.omitted) {
        if (param.byRef && provided.slot) {
          slot = provided.slot;
        } else {
          const raw = provided.slot ? provided.slot.value : provided.value;
          slot = { name: param.name, value: coerceValue(raw, param.typeName), typeName: param.typeName };
        }
      } else if (param.optional) {
        let value: VbaValue = defaultValueForType(param.typeName);
        if (param.defaultValue) {
          value = yield* this.evalExpr(param.defaultValue, frame);
          value = coerceValue(value, param.typeName);
        }
        slot = { name: param.name, value, typeName: param.typeName };
      } else {
        slot = { name: param.name, value: defaultValueForType(param.typeName), typeName: param.typeName };
      }
      frame.locals.set(key, slot);
    }

    if (proc.kind === 'function' || proc.kind === 'propertyGet') {
      const returnSlot: Slot = {
        name: proc.name,
        value: defaultValueForType(proc.returnType),
        typeName: proc.returnType,
      };
      frame.returnSlot = returnSlot;
      frame.locals.set(lower(proc.name), returnSlot);
    }

    this.callStack.push(frame);
    this.framesById.set(frame.id, frame);
    let result: VbaValue;
    try {
      try {
        yield* this.executeBlock(proc.body, frame);
      } catch (error) {
        if (error instanceof ExitSignal && (error.kind === 'sub' || error.kind === 'function' || error.kind === 'property')) {
          // Exit Sub/Function/Property 正常返回。
        } else {
          throw error;
        }
      }
      result = frame.returnSlot ? frame.returnSlot.value : undefined;
    } catch (error) {
      if (!this.errorFrames) { this.errorFrames = this.snapshotStack(); }
      throw error;
    } finally {
      this.callStack.pop();
    }
    void callLine;
    return result;
  }

  private *executeBlock(stmts: Stmt[], frame: Frame): Generator<RuntimeYield, void, void> {
    for (const stmt of stmts) {
      frame.currentStmt = stmt;
      frame.line = stmt.line;
      frame.endLine = stmt.endLine;
      yield { kind: 'statement', frame, stmt };
      yield* this.executeStatement(stmt, frame);
    }
  }

  private *executeStatement(stmt: Stmt, frame: Frame): Generator<RuntimeYield, void, void> {
    switch (stmt.kind) {
      case 'noop':
        return;
      case 'unsupported':
        throw new VbaRuntimeError(`Unsupported VBA statement: ${stmt.text}`, stmt.line, frame.module.name);
      case 'end':
        throw new VbaEndSignal('End');
      case 'exit':
        throw new ExitSignal(stmt.what);
      case 'assign': {
        const target = stmt.target;
        if (target.indices && target.indices.length > 0) {
          const slot = this.lookupSlot(frame, target.name);
          if (!slot || !(slot.value instanceof VbaArray)) {
            throw new VbaRuntimeError(`Expected array: ${target.name}`, stmt.line, frame.module.name);
          }
          const indices: number[] = [];
          for (const indexExpr of target.indices) {
            indices.push(toIntegerValue(yield* this.evalExpr(indexExpr, frame)));
          }
          const value = yield* this.evalExpr(stmt.value, frame);
          slot.value.set(indices[0]!, value);
          return;
        }
        const slot = this.resolveAssignmentSlot(frame, target.name, stmt.line);
        const value = yield* this.evalExpr(stmt.value, frame);
        slot.value = stmt.isSet ? value : coerceValue(value, slot.typeName);
        return;
      }
      case 'call':
        yield* this.executeCall(stmt, frame);
        return;
      case 'print': {
        const evaluated = yield* this.evalPrintParts(stmt.parts, frame);
        this.emitOutput(evaluated.text + (evaluated.newline ? '\n' : ''));
        return;
      }
      case 'if': {
        for (const branch of stmt.branches) {
          const condition = yield* this.evalExpr(branch.cond, frame);
          if (truthy(condition)) {
            yield* this.executeBlock(branch.body, frame);
            return;
          }
        }
        if (stmt.elseBody) { yield* this.executeBlock(stmt.elseBody, frame); }
        return;
      }
      case 'for': {
        const start = toNumberValue(yield* this.evalExpr(stmt.start, frame));
        const end = toNumberValue(yield* this.evalExpr(stmt.end, frame));
        const step = stmt.step ? toNumberValue(yield* this.evalExpr(stmt.step, frame)) : 1;
        if (step === 0) { throw new VbaRuntimeError('For loop step cannot be zero', stmt.line, frame.module.name); }
        const slot = this.resolveAssignmentSlot(frame, stmt.varName, stmt.line);
        let current = start;
        slot.value = coerceValue(current, slot.typeName);
        while ((step > 0 && current <= end) || (step < 0 && current >= end)) {
          try {
            yield* this.executeBlock(stmt.body, frame);
          } catch (error) {
            if (error instanceof ExitSignal && error.kind === 'for') { break; }
            throw error;
          }
          current += step;
          slot.value = coerceValue(current, slot.typeName);
        }
        return;
      }
      case 'foreach': {
        const collection = yield* this.evalExpr(stmt.collection, frame);
        let items: VbaValue[];
        if (collection instanceof VbaArray) {
          items = collection.items;
        } else if (typeof collection === 'string') {
          items = collection.split('');
        } else {
          throw new VbaRuntimeError('For Each requires an array', stmt.line, frame.module.name);
        }
        const slot = this.resolveAssignmentSlot(frame, stmt.varName, stmt.line);
        for (const item of items) {
          slot.value = coerceValue(item, slot.typeName);
          try {
            yield* this.executeBlock(stmt.body, frame);
          } catch (error) {
            if (error instanceof ExitSignal && error.kind === 'for') { break; }
            throw error;
          }
        }
        return;
      }
      case 'do': {
        const conditionPasses = (info: { until: boolean; cond: Expr }, value: VbaValue): boolean => info.until ? !truthy(value) : truthy(value);
        for (;;) {
          if (stmt.pre) {
            const value = yield* this.evalExpr(stmt.pre.cond, frame);
            if (!conditionPasses(stmt.pre, value)) { break; }
          }
          try {
            yield* this.executeBlock(stmt.body, frame);
          } catch (error) {
            if (error instanceof ExitSignal && error.kind === 'do') { break; }
            throw error;
          }
          if (stmt.post) {
            const value = yield* this.evalExpr(stmt.post.cond, frame);
            if (!conditionPasses(stmt.post, value)) { break; }
          }
          if (!stmt.pre && !stmt.post) {
            // 无限循环依赖 Exit Do / End。
            continue;
          }
        }
        return;
      }
      case 'while': {
        for (;;) {
          const condition = yield* this.evalExpr(stmt.cond, frame);
          if (!truthy(condition)) { break; }
          try {
            yield* this.executeBlock(stmt.body, frame);
          } catch (error) {
            if (error instanceof ExitSignal && error.kind === 'while') { break; }
            throw error;
          }
        }
        return;
      }
      case 'select': {
        const subject = yield* this.evalExpr(stmt.expr, frame);
        let elseClause: SelectCaseClause | undefined;
        let matched: SelectCaseClause | undefined;
        for (const clause of stmt.cases) {
          if (clause.tests === 'else') {
            elseClause = clause;
            continue;
          }
          for (const test of clause.tests) {
            if (test.kind === 'value' && test.expr) {
              const value = yield* this.evalExpr(test.expr, frame);
              if (valuesEqual(subject, value, frame.module.options.compareText)) { matched = clause; break; }
            } else if (test.kind === 'range' && test.from && test.to) {
              const from = yield* this.evalExpr(test.from, frame);
              const to = yield* this.evalExpr(test.to, frame);
              const cmpFrom = compareOrdered(subject, from, frame.module.options.compareText);
              const cmpTo = compareOrdered(subject, to, frame.module.options.compareText);
              if (cmpFrom !== undefined && cmpTo !== undefined && cmpFrom >= 0 && cmpTo <= 0) { matched = clause; break; }
            } else if (test.kind === 'is' && test.op && test.expr) {
              const value = yield* this.evalExpr(test.expr, frame);
              const cmp = compareOrdered(subject, value, frame.module.options.compareText);
              if (cmp !== undefined && this.applyComparisonOp(test.op, cmp)) { matched = clause; break; }
            }
          }
          if (matched) { break; }
        }
        const chosen = matched ?? elseClause;
        if (chosen) { yield* this.executeBlock(chosen.body, frame); }
        return;
      }
      case 'dim': {
        for (const decl of stmt.decls) {
          const key = lower(decl.name);
          if (frame.locals.has(key)) { continue; }
          let value: VbaValue;
          if (decl.dims) {
            value = yield* this.createArray(decl.dims, frame, decl.typeName);
          } else if (decl.init) {
            value = coerceValue(yield* this.evalExpr(decl.init, frame), decl.typeName);
          } else {
            value = defaultValueForType(decl.typeName);
          }
          frame.locals.set(key, { name: decl.name, value, typeName: decl.typeName });
        }
        return;
      }
      case 'const': {
        for (const decl of stmt.decls) {
          const key = lower(decl.name);
          const value = coerceValue(yield* this.evalExpr(decl.value, frame), decl.typeName);
          frame.locals.set(key, { name: decl.name, value, typeName: decl.typeName, isConst: true });
        }
        return;
      }
      case 'redim': {
        for (const decl of stmt.decls) {
          const key = lower(decl.name);
          let slot = frame.locals.get(key) ?? frame.module.globals.get(key);
          if (!slot) {
            if (frame.module.options.explicit && !this.immediateMode) {
              throw new VbaRuntimeError(`Variable not defined: ${decl.name}`, stmt.line, frame.module.name);
            }
            slot = { name: decl.name, value: undefined };
            frame.locals.set(key, slot);
          }
          const previous = slot.value instanceof VbaArray ? slot.value : undefined;
          const next = yield* this.createArray(decl.dims ?? [], frame, decl.typeName);
          if (stmt.preserve && previous) {
            for (let i = 0; i < Math.min(previous.items.length, next.items.length); i += 1) {
              next.items[i] = previous.items[i]!;
            }
          }
          slot.value = next;
          if (decl.typeName) { slot.typeName = decl.typeName; }
        }
        return;
      }
    }
  }

  private applyComparisonOp(op: string, cmp: number): boolean {
    switch (op) {
      case '=': return cmp === 0;
      case '<>': return cmp !== 0;
      case '<': return cmp < 0;
      case '<=': return cmp <= 0;
      case '>': return cmp > 0;
      case '>=': return cmp >= 0;
      default: return false;
    }
  }

  private resolveAssignmentSlot(frame: Frame, name: string, line: number): Slot {
    const existing = this.lookupSlot(frame, name);
    if (existing) { return existing; }
    if (frame.module.options.explicit && !this.immediateMode) {
      throw new VbaRuntimeError(`Variable not defined: ${name}`, line, frame.module.name);
    }
    const slot: Slot = { name, value: undefined };
    frame.locals.set(lower(name), slot);
    return slot;
  }

  private lookupSlot(frame: Frame, name: string): Slot | undefined {
    const key = lower(name);
    const local = frame.locals.get(key);
    if (local) { return local; }
    const ownGlobal = frame.module.globals.get(key);
    if (ownGlobal) { return ownGlobal; }
    for (const module of this.modules.values()) {
      if (module === frame.module) { continue; }
      const global = module.globals.get(key);
      if (global) { return global; }
    }
    return undefined;
  }

  private findProcedure(name: string, currentModule: ModuleRuntime | undefined): { proc: Procedure; module: ModuleRuntime } | undefined {
    const trimmed = name.trim();
    const dotIndex = trimmed.lastIndexOf('.');
    if (dotIndex > 0) {
      const moduleName = lower(trimmed.slice(0, dotIndex));
      const procName = lower(trimmed.slice(dotIndex + 1));
      const module = this.modules.get(moduleName);
      const proc = module?.procedures.get(procName);
      return module && proc ? { proc, module } : undefined;
    }
    const key = lower(trimmed);
    if (currentModule) {
      const proc = currentModule.procedures.get(key);
      if (proc) { return { proc, module: currentModule }; }
    }
    for (const module of this.modules.values()) {
      if (module === currentModule) { continue; }
      const proc = module.procedures.get(key);
      if (proc) { return { proc, module } };
    }
    return undefined;
  }

  private *createArray(dims: DimBound[], frame: Frame, elementTypeName?: string): Generator<RuntimeYield, VbaArray, void> {
    if (dims.length === 0) {
      return new VbaArray([], frame.module.options.base);
    }
    const bounds: Array<{ lower: number; upper: number }> = [];
    for (const dim of dims) {
      const lower = dim.lower ? toIntegerValue(yield* this.evalExpr(dim.lower, frame)) : frame.module.options.base;
      const upper = toIntegerValue(yield* this.evalExpr(dim.upper, frame));
      bounds.push({ lower, upper });
    }
    // 运行时只完整支持一维数组；多维按各维长度展平为一维并保留第一维下界。
    let total = 1;
    for (const bound of bounds) {
      total *= Math.max(0, bound.upper - bound.lower + 1);
    }
    const items: VbaValue[] = [];
    for (let i = 0; i < total; i += 1) {
      items.push(defaultValueForType(elementTypeName));
    }
    return new VbaArray(items, bounds[0]!.lower);
  }

  private *evalPrintParts(parts: PrintPart[], frame: Frame): Generator<RuntimeYield, { text: string; newline: boolean }, void> {
    let text = '';
    for (const part of parts) {
      if (part.expr) {
        const value = yield* this.evalExpr(part.expr, frame);
        text += formatPrintValue(value);
      }
      if (part.sep === ',') {
        text = padToPrintZone(text);
      }
    }
    const last = parts[parts.length - 1];
    const newline = parts.length === 0 || last?.sep !== ';';
    return { text, newline };
  }

  private *evalCallArgs(args: CallArg[], frame: Frame): Generator<RuntimeYield, EvaluatedArg[], void> {
    const result: EvaluatedArg[] = [];
    for (const arg of args) {
      if (arg.omitted) {
        result.push({ omitted: true });
        continue;
      }
      if (arg.expr.kind === 'var') {
        const slot = this.lookupSlot(frame, arg.expr.name);
        if (slot) {
          result.push({ value: slot.value, slot });
          continue;
        }
      }
      const value = yield* this.evalExpr(arg.expr, frame);
      result.push({ value });
    }
    return result;
  }

  private *executeCall(stmt: Extract<Stmt, { kind: 'call' }>, frame: Frame): Generator<RuntimeYield, void, void> {
    const lowerName = lower(stmt.name);
    const args = yield* this.evalCallArgs(stmt.args, frame);
    if (this.isBuiltinName(stmt.name)) {
      const values = args.map(arg => arg.slot ? arg.slot.value : arg.value);
      this.callBuiltin(lowerName, values, frame, stmt.line);
      return;
    }
    const resolved = this.findProcedure(stmt.name, frame.module);
    if (!resolved) {
      throw new VbaRuntimeError(`Sub or Function not defined: ${stmt.name}`, stmt.line, frame.module.name);
    }
    yield* this.executeProcedure(resolved.proc, resolved.module, args, stmt.line);
  }

  private *evalExpr(expr: Expr, frame: Frame): Generator<RuntimeYield, VbaValue, void> {
    switch (expr.kind) {
      case 'literal':
        return expr.value;
      case 'var': {
        const slot = this.lookupSlot(frame, expr.name);
        if (slot) { return slot.value; }
        const constant = builtinConstant(expr.name);
        if (constant !== NOT_FOUND) { return constant; }
        if (frame.module.options.explicit && !this.immediateMode) {
          throw new VbaRuntimeError(`Variable not defined: ${expr.name}`, expr.line, frame.module.name);
        }
        return undefined;
      }
      case 'call': {
        const slot = this.lookupSlot(frame, expr.name);
        if (slot && slot.value instanceof VbaArray) {
          if (expr.args.length === 0) {
            throw new VbaRuntimeError(`Array index expected for ${expr.name}`, expr.line, frame.module.name);
          }
          const firstIndex = yield* this.evalExpr(expr.args[0]!.expr, frame);
          return slot.value.get(toIntegerValue(firstIndex));
        }
        if (slot && expr.args.length > 0) {
          throw new VbaRuntimeError(`Type mismatch: ${expr.name} is not an array`, expr.line, frame.module.name);
        }
        const args = yield* this.evalCallArgs(expr.args, frame);
        const lowerName = lower(expr.name);
        if (this.isBuiltinName(expr.name)) {
          const values = args.map(arg => arg.slot ? arg.slot.value : arg.value);
          return this.callBuiltin(lowerName, values, frame, expr.line);
        }
        const resolved = this.findProcedure(expr.name, frame.module);
        if (!resolved) {
          throw new VbaRuntimeError(`Sub or Function not defined: ${expr.name}`, expr.line, frame.module.name);
        }
        return yield* this.executeProcedure(resolved.proc, resolved.module, args, expr.line);
      }
      case 'unary': {
        const value = yield* this.evalExpr(expr.operand, frame);
        const numeric = toNumberValue(value);
        return expr.op === '-' ? -numeric : numeric;
      }
      case 'not': {
        const value = yield* this.evalExpr(expr.operand, frame);
        if (typeof value === 'number') { return ~Math.trunc(value); }
        return !truthy(value);
      }
      case 'binary': {
        const left = yield* this.evalExpr(expr.left, frame);
        const right = yield* this.evalExpr(expr.right, frame);
        return this.applyBinary(expr.op, left, right, frame.module.options.compareText);
      }
      case 'member':
        throw new VbaRuntimeError(`Object member access is not supported: .${expr.name}`, expr.line, frame.module.name);
    }
  }

  private applyBinary(op: string, left: VbaValue, right: VbaValue, compareText: boolean): VbaValue {
    switch (op) {
      case '+': {
        if (typeof left === 'string' && typeof right === 'string') { return left + right; }
        if (left === undefined || right === undefined) {
          if (typeof left === 'string' || typeof right === 'string') { return toStrValue(left) + toStrValue(right); }
        }
        return toNumberValue(left) + toNumberValue(right);
      }
      case '-': return toNumberValue(left) - toNumberValue(right);
      case '*': return toNumberValue(left) * toNumberValue(right);
      case '/': {
        const divisor = toNumberValue(right);
        if (divisor === 0) { throw new VbaRuntimeError('Division by zero'); }
        return toNumberValue(left) / divisor;
      }
      case '\\': {
        const divisor = toIntegerValue(right);
        if (divisor === 0) { throw new VbaRuntimeError('Division by zero'); }
        return Math.trunc(toIntegerValue(left) / divisor);
      }
      case 'mod': {
        const divisor = toIntegerValue(right);
        if (divisor === 0) { throw new VbaRuntimeError('Division by zero'); }
        const dividend = toIntegerValue(left);
        return dividend - Math.trunc(dividend / divisor) * divisor;
      }
      case '^': return Math.pow(toNumberValue(left), toNumberValue(right));
      case '&': return toStrValue(left) + toStrValue(right);
      case '=': return valuesEqual(left, right, compareText);
      case '<>': return !valuesEqual(left, right, compareText);
      case '<':
      case '<=':
      case '>':
      case '>=': {
        const cmp = compareOrdered(left, right, compareText);
        if (cmp === undefined) { return false; }
        return this.applyComparisonOp(op, cmp);
      }
      case 'like': {
        const pattern = toStrValue(right);
        const subject = toStrValue(left);
        return vbaLikeToRegExp(pattern, compareText).test(subject);
      }
      case 'is': {
        if (left === null || right === null) { return left === right; }
        return left === right;
      }
      case 'and': {
        if (typeof left === 'number' || typeof right === 'number') {
          return (toIntegerValue(left) & toIntegerValue(right));
        }
        return truthy(left) && truthy(right);
      }
      case 'or': {
        if (typeof left === 'number' || typeof right === 'number') {
          return (toIntegerValue(left) | toIntegerValue(right));
        }
        return truthy(left) || truthy(right);
      }
      case 'xor': {
        if (typeof left === 'number' || typeof right === 'number') {
          return (toIntegerValue(left) ^ toIntegerValue(right));
        }
        return truthy(left) !== truthy(right);
      }
      case 'eqv': return truthy(left) === truthy(right);
      case 'imp': return !truthy(left) || truthy(right);
      default:
        throw new VbaRuntimeError(`Unknown operator: ${op}`);
    }
  }

  private isBuiltinName(name: string): boolean {
    const lowerName = lower(name);
    return BUILTIN_FUNCTIONS.has(lowerName) || BUILTIN_FUNCTIONS.has(lowerName.replace(/\$$/, ''));
  }

  private callBuiltin(name: string, args: VbaValue[], frame: Frame, line?: number): VbaValue {
    const fn = lower(name).replace(/\$$/, '');
    const arg = (index: number): VbaValue => args[index];
    const str = (index: number): string => toStrValue(arg(index));
    const num = (index: number): number => toNumberValue(arg(index));
    try {
      switch (fn) {
        case 'array': return new VbaArray([...args], frame.module.options.base);
        case 'lbound': {
          const array = arg(0);
          if (!(array instanceof VbaArray)) { throw new VbaRuntimeError('Type mismatch: LBound expects an array'); }
          return array.lower;
        }
        case 'ubound': {
          const array = arg(0);
          if (!(array instanceof VbaArray)) { throw new VbaRuntimeError('Type mismatch: UBound expects an array'); }
          return array.upper;
        }
        case 'split': {
          const source = str(0);
          const delimiter = args.length >= 2 && arg(1) !== undefined ? str(1) : ' ';
          const limit = args.length >= 3 && arg(2) !== undefined ? toIntegerValue(arg(2)) : -1;
          if (source === '') { return new VbaArray([], frame.module.options.base); }
          if (delimiter === '') { return new VbaArray([source], frame.module.options.base); }
          let pieces: string[];
          if (limit > 0) {
            pieces = [];
            let rest = source;
            while (pieces.length < limit - 1) {
              const index = rest.indexOf(delimiter);
              if (index < 0) { break; }
              pieces.push(rest.slice(0, index));
              rest = rest.slice(index + delimiter.length);
            }
            pieces.push(rest);
          } else {
            pieces = source.split(delimiter);
          }
          return new VbaArray(pieces, frame.module.options.base);
        }
        case 'join': {
          const array = arg(0);
          if (!(array instanceof VbaArray)) { throw new VbaRuntimeError('Type mismatch: Join expects an array'); }
          const delimiter = args.length >= 2 && arg(1) !== undefined ? str(1) : ' ';
          return array.items.map(item => toStrValue(item)).join(delimiter);
        }
        case 'len': return str(0).length;
        case 'left': {
          const n = toIntegerValue(arg(1));
          if (n < 0) { throw new VbaRuntimeError('Invalid procedure call or argument: Left'); }
          return str(0).slice(0, n);
        }
        case 'right': {
          const n = toIntegerValue(arg(1));
          if (n < 0) { throw new VbaRuntimeError('Invalid procedure call or argument: Right'); }
          return n === 0 ? '' : str(0).slice(-n);
        }
        case 'mid': {
          const source = str(0);
          const start = toIntegerValue(arg(1));
          if (start < 1) { throw new VbaRuntimeError('Invalid procedure call or argument: Mid'); }
          if (args.length >= 3) {
            return source.slice(start - 1, start - 1 + toIntegerValue(arg(2)));
          }
          return source.slice(start - 1);
        }
        case 'instr':
        case 'instrrev': {
          let start = 1;
          let haystack: string;
          let needle: string;
          let compareFlag: VbaValue = frame.module.options.compareText ? 1 : 0;
          if (args.length <= 2) {
            haystack = str(0);
            needle = str(1);
          } else if (args.length === 3 && typeof arg(0) === 'number') {
            start = toIntegerValue(arg(0));
            haystack = str(1);
            needle = str(2);
          } else if (args.length === 3) {
            haystack = str(0);
            needle = str(1);
            compareFlag = arg(2);
          } else {
            start = toIntegerValue(arg(0));
            haystack = str(1);
            needle = str(2);
            compareFlag = arg(3);
          }
          const caseInsensitive = toIntegerValue(compareFlag) !== 0;
          const source = caseInsensitive ? haystack.toLowerCase() : haystack;
          const target = caseInsensitive ? needle.toLowerCase() : needle;
          if (fn === 'instrrev') {
            const limit = start === 1 && args.length <= 2 ? source.length : Math.min(source.length, Math.max(0, start));
            const index = source.lastIndexOf(target, limit - 1);
            return index + 1;
          }
          if (start < 1) { start = 1; }
          if (start > source.length + 1) { return 0; }
          if (target === '') { return start; }
          const index = source.indexOf(target, start - 1);
          return index >= 0 ? index + 1 : 0;
        }
        case 'replace': {
          const source = str(0);
          const find = str(1);
          const replacement = args.length >= 3 && arg(2) !== undefined ? str(2) : '';
          const start = args.length >= 4 && arg(3) !== undefined ? Math.max(1, toIntegerValue(arg(3))) : 1;
          const count = args.length >= 5 && arg(4) !== undefined ? toIntegerValue(arg(4)) : -1;
          const compareFlag = args.length >= 6 && arg(5) !== undefined ? toIntegerValue(arg(5)) : (frame.module.options.compareText ? 1 : 0);
          if (find === '' || start > source.length) { return source; }
          const prefix = source.slice(0, start - 1);
          let rest = source.slice(start - 1);
          const caseInsensitive = compareFlag !== 0;
          let replaced = 0;
          let result = '';
          for (;;) {
            const haystack = caseInsensitive ? rest.toLowerCase() : rest;
            const needle = caseInsensitive ? find.toLowerCase() : find;
            const index = haystack.indexOf(needle);
            if (index < 0 || (count >= 0 && replaced >= count)) {
              result += rest;
              break;
            }
            result += rest.slice(0, index) + replacement;
            rest = rest.slice(index + find.length);
            replaced += 1;
          }
          return prefix + result;
        }
        case 'trim': return str(0).trim();
        case 'ltrim': return str(0).replace(/^\s+/, '');
        case 'rtrim': return str(0).replace(/\s+$/, '');
        case 'ucase': return str(0).toUpperCase();
        case 'lcase': return str(0).toLowerCase();
        case 'cstr': return toStrValue(arg(0));
        case 'cint': return bankersRound(toNumberValue(arg(0)));
        case 'clng': return bankersRound(toNumberValue(arg(0)));
        case 'cbyte': return bankersRound(toNumberValue(arg(0)));
        case 'cdbl':
        case 'csng':
        case 'ccur': return toNumberValue(arg(0));
        case 'cbool': return truthy(arg(0));
        case 'cdate': return arg(0);
        case 'isnumeric': {
          const value = arg(0);
          if (typeof value === 'number') { return Number.isFinite(value); }
          if (typeof value === 'string') { return parseNumericString(value) !== undefined; }
          return false;
        }
        case 'isempty': return arg(0) === undefined;
        case 'isnull': return arg(0) === null;
        case 'isarray': return arg(0) instanceof VbaArray;
        case 'isobject': return arg(0) === null;
        case 'abs': return Math.abs(num(0));
        case 'round': {
          const digits = args.length >= 2 && arg(1) !== undefined ? toIntegerValue(arg(1)) : 0;
          const factor = Math.pow(10, digits);
          return bankersRound(num(0) * factor) / factor;
        }
        case 'int': return Math.floor(num(0));
        case 'fix': return Math.trunc(num(0));
        case 'sgn': {
          const value = num(0);
          return value > 0 ? 1 : value < 0 ? -1 : 0;
        }
        case 'sqr': return Math.sqrt(num(0));
        case 'format': return formatNumberWithPattern(num(0), args.length >= 2 && arg(1) !== undefined ? str(1) : '');
        case 'msgbox': {
          const prompt = str(0);
          const title = args.length >= 3 && arg(2) !== undefined ? str(2) : '';
          this.emitOutput(`[MsgBox] ${prompt}${title ? ` (${title})` : ''}\n`);
          return 1;
        }
        case 'inputbox': {
          const prompt = str(0);
          this.emitOutput(`[InputBox] ${prompt}\n`);
          return '';
        }
        case 'iif': return truthy(arg(0)) ? arg(1) : arg(2);
        case 'chr': return String.fromCharCode(toIntegerValue(arg(0)));
        case 'asc': {
          const text = str(0);
          return text.length > 0 ? text.charCodeAt(0) : 0;
        }
        case 'val': {
          const match = /^[\s]*[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?/.exec(str(0));
          return match ? Number(match[0].trim()) : 0;
        }
        case 'str': {
          const value = num(0);
          return value >= 0 ? ` ${formatNumber(value)}` : formatNumber(value);
        }
        case 'space': return ' '.repeat(Math.max(0, toIntegerValue(arg(0))));
        case 'string': {
          const count = Math.max(0, toIntegerValue(arg(0)));
          const raw = arg(1);
          const ch = typeof raw === 'number' ? String.fromCharCode(raw) : (toStrValue(raw)[0] ?? ' ');
          return ch.repeat(count);
        }
        case 'typename': {
          const value = arg(0);
          if (value instanceof VbaArray) { return 'Variant()'; }
          return inferTypeName(value);
        }
        case 'now': return new Date().toLocaleString();
        case 'date': return new Date().toLocaleDateString();
        case 'time': return new Date().toLocaleTimeString();
        case 'timer': {
          const now = new Date();
          return now.getHours() * 3600 + now.getMinutes() * 60 + now.getSeconds() + now.getMilliseconds() / 1000;
        }
        case 'rnd': return Math.random();
        case 'beep':
        case 'doevents':
        case 'randomize': return undefined;
        default:
          throw new VbaRuntimeError(`Sub or Function not defined: ${name}`, line, frame.module.name);
      }
    } catch (error) {
      if (error instanceof VbaRuntimeError && error.line === undefined) {
        throw new VbaRuntimeError(error.message, line, frame.module.name);
      }
      throw error;
    }
  }

  private runGeneratorSync<T>(generator: Generator<RuntimeYield, T, void>): T {
    let step = generator.next();
    while (!step.done) {
      step = generator.next();
    }
    return step.value;
  }

  /** 供调试适配器直接运行已解析为 AST 的语句（目前内部使用）。 */
  runStatementForTest(stmt: Stmt, frameId?: number): void {
    const frame = this.resolveEvalFrame(frameId);
    this.runGeneratorSync(this.executeStatement(stmt, frame));
  }
}

function tokenizeSnippet(text: string): Token[] {
  const singleLine = text.replace(/\r?\n/g, ' ');
  const { tokens } = lexLine(singleLine, 1);
  return tokens;
}

// ---------------------------------------------------------------------------
// 真实 VBE 调试：代码插桩与协作式辅助模块
// ---------------------------------------------------------------------------

function escapeVbaString(text: string): string {
  return text.replace(/"/g, '""').replace(/[\r\n]+/g, ' ');
}

function lineEndsWithContinuation(line: string): boolean {
  // 忽略字符串与注释后，判断末尾是否为独立的 `_`。
  let inString = false;
  let code = '';
  for (let i = 0; i < line.length; i += 1) {
    const ch = line[i]!;
    if (inString) {
      if (ch === '"') {
        if (line[i + 1] === '"') { code += '""'; i += 1; }
        else { inString = false; code += '"'; }
      }
      continue;
    }
    if (ch === '"') { inString = true; code += ch; continue; }
    if (ch === "'") { break; }
    code += ch;
  }
  const trimmed = code.replace(/\s+$/, '');
  if (!trimmed.endsWith('_')) { return false; }
  if (trimmed.length === 1) { return true; }
  const before = trimmed[trimmed.length - 2]!;
  return /\s/.test(before);
}

function isProcedureStartLine(trimmed: string): boolean {
  if (/^\s*(?:Declare\b)/i.test(trimmed)) { return false; }
  return /^(?:(?:Public|Private|Friend|Static)\s+)*(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+[A-Za-z_][A-Za-z0-9_]*/i.test(trimmed);
}

function isProcedureEndLine(trimmed: string): boolean {
  return /^End\s+(?:Sub|Function|Property)\b/i.test(trimmed);
}

function isInstrumentableLine(trimmed: string): boolean {
  if (!trimmed) { return false; }
  if (trimmed.startsWith("'")) { return false; }
  if (/^Rem(?:\s|$)/i.test(trimmed)) { return false; }
  if (trimmed.startsWith('#')) { return false; }
  if (/^(?:Option|Attribute|Declare|Event|Implements|Type|Enum|VERSION|BEGIN|END)\b/i.test(trimmed)) { return false; }
  if (/^(?:Public|Private|Friend|Static|Dim|Const|Global)\b/i.test(trimmed) && !isProcedureStartLine(trimmed)) { return false; }
  if (/^(?:End\s+(?:If|Select|With|Type|Enum|Sub|Function|Property)|ElseIf\b|Else\b|Case\b|Loop\b|Next\b|Wend\b|With\b)/i.test(trimmed)) { return false; }
  if (/^(?:(?:Public|Private|Friend|Static)\s+)*(?:Sub|Function|Property)\b/i.test(trimmed)) { return false; }
  // 标签行 `Label:`（不含冒号后的其他语句）。
  if (/^[A-Za-z_][A-Za-z0-9_]*:\s*(?:'.*)?$/.test(trimmed)) { return false; }
  return true;
}

function isProcedureExitLine(trimmed: string): boolean {
  return /^Exit\s+(?:Sub|Function|Property)\b/i.test(trimmed);
}

function isLocalDeclarationLine(trimmed: string): boolean {
  return /^(?:Dim|Static|Const)\s+/i.test(trimmed);
}

function parseLocalDeclarationNames(line: string): string[] {
  const { tokens } = lexLine(line, 1);
  const first = firstWord(tokens);
  if (first !== 'dim' && first !== 'static' && first !== 'const') { return []; }
  const names: string[] = [];
  for (const part of splitCommaTopLevel(tokens.slice(1))) {
    let index = 0;
    if (tokenIsWord(part[index], 'withevents')) { index += 1; }
    const token = part[index];
    if (token && token.kind === 'ident') { names.push(token.text); }
  }
  return names;
}

const NON_ASSIGNMENT_KEYWORDS = new Set([
  'if', 'elseif', 'else', 'end', 'while', 'wend', 'do', 'loop', 'select', 'case', 'with', 'on',
  'resume', 'goto', 'gosub', 'exit', 'call', 'debug', 'print', 'dim', 'static', 'const', 'redim',
  'erase', 'randomize', 'close', 'open', 'next', 'type', 'enum', 'sub', 'function', 'property',
  'public', 'private', 'friend', 'foreach',
]);

function parseAssignedLocalNames(line: string): string[] {
  const { tokens } = lexLine(line, 1);
  if (tokens.length === 0) { return []; }
  const first = firstWord(tokens);
  if (first === 'for') {
    const nameToken = tokens[1];
    if (nameToken?.kind === 'ident' && tokenIsOp(tokens[2], '=')) { return [nameToken.text]; }
    return [];
  }
  let effective = tokens;
  if ((first === 'set' || first === 'let') && tokens.length > 1) {
    effective = tokens.slice(1);
  } else if (NON_ASSIGNMENT_KEYWORDS.has(first)) {
    return [];
  }
  const eqIndex = findTopLevelIndex(effective, token => tokenIsOp(token, '='));
  if (eqIndex !== 1) { return []; }
  const target = effective[0];
  return target && target.kind === 'ident' ? [target.text] : [];
}

function parseProcedureHeaderInfo(signatureLines: string[]): { name: string; params: string[] } | undefined {
  const combined = signatureLines.map(line => line.replace(/_\s*(?:'.*)?$/, '')).join(' ');
  const { tokens } = lexLine(combined, 1);
  const header = parseProcedureHeader(tokens);
  if (!header) { return undefined; }
  return { name: header.name, params: header.params.map(param => param.name) };
}

/**
 * 为真实 VBE 调试插桩：在每个可执行语句前插入单行协作探针，并在过程入口/出口与局部变量变更处插入辅助探针。
 * 保留原始行（含 VBE 头、过程签名、注释与续行）不变，只新增探针行。
 */
export function instrumentModuleForVbeDebug(
  code: string,
  moduleName: string,
  breakpointLines: number[],
  endpointUrl: string,
  authToken = '',
): VbeInstrumentationResult {
  const eol = code.includes('\r\n') ? '\r\n' : '\n';
  const hadTrailingNewline = /(?:\r\n|\n|\r)$/.test(code);
  const lines = code.split(/\r?\n|\r/);
  if (hadTrailingNewline && lines.length > 0 && lines[lines.length - 1] === '') {
    lines.pop();
  }
  const breakpointSet = new Set(breakpointLines.filter(line => Number.isFinite(line) && line >= 1).map(line => Math.floor(line)));
  const moduleLiteral = escapeVbaString(moduleName);
  const endpointLiteral = escapeVbaString(endpointUrl);
  const tokenLiteral = authToken ? escapeVbaString(authToken) : '';
  const tokenArg = tokenLiteral ? `, "${tokenLiteral}"` : '';
  const lineMap: VbeInstrumentationLineMap = {
    instrumentedToOriginal: {},
    originalToInstrumented: {},
    insertedLines: [],
  };
  const outputLines: string[] = [];
  let inProcedure = false;
  let inContinuation = false;
  let procedureSignature: { lines: string[]; indent: string } | undefined;

  const pushOriginal = (originalLineNumber: number, text: string): void => {
    outputLines.push(text);
    const instrumentedLine = outputLines.length;
    lineMap.instrumentedToOriginal[instrumentedLine] = originalLineNumber;
    if (lineMap.originalToInstrumented[originalLineNumber] === undefined) {
      lineMap.originalToInstrumented[originalLineNumber] = instrumentedLine;
    }
  };

  const pushInsertedLine = (text: string, originalLineNumber: number, beforeOriginal: boolean): void => {
    outputLines.push(text);
    const instrumentedLine = outputLines.length;
    lineMap.instrumentedToOriginal[instrumentedLine] = originalLineNumber;
    lineMap.insertedLines.push(instrumentedLine);
    if (beforeOriginal || lineMap.originalToInstrumented[originalLineNumber] === undefined) {
      lineMap.originalToInstrumented[originalLineNumber] = instrumentedLine;
    }
  };

  const emitProcedureEntry = (info: { name: string; params: string[] }, originalLineNumber: number, indent: string): void => {
    const procLiteral = escapeVbaString(info.name);
    pushInsertedLine(
      `${indent}VBAdminxDebugEnter "${moduleLiteral}", "${procLiteral}", "${endpointLiteral}"${tokenArg}`,
      originalLineNumber,
      false,
    );
    for (const param of info.params) {
      pushInsertedLine(
        `${indent}VBAdminxDebugRegisterLocal "${escapeVbaString(param)}", ${param}`,
        originalLineNumber,
        false,
      );
    }
  };

  const emitLocalRegistrations = (line: string, trimmed: string, originalLineNumber: number, indent: string): void => {
    let names: string[] = [];
    if (isLocalDeclarationLine(trimmed)) {
      names = parseLocalDeclarationNames(line);
    } else {
      names = parseAssignedLocalNames(line);
    }
    for (const name of [...new Set(names)]) {
      pushInsertedLine(
        `${indent}VBAdminxDebugRegisterLocal "${escapeVbaString(name)}", ${name}`,
        originalLineNumber,
        false,
      );
    }
  };

  for (let i = 0; i < lines.length; i += 1) {
    const originalLineNumber = i + 1;
    const line = lines[i] ?? '';
    const trimmed = line.trim();
    const indent = /^\s*/.exec(line)?.[0] ?? '';

    if (procedureSignature) {
      pushOriginal(originalLineNumber, line);
      procedureSignature.lines.push(line);
      if (!lineEndsWithContinuation(line)) {
        const info = parseProcedureHeaderInfo(procedureSignature.lines);
        if (info) {
          emitProcedureEntry(info, originalLineNumber, procedureSignature.indent);
        }
        procedureSignature = undefined;
        inContinuation = false;
      }
      continue;
    }

    if (!inProcedure) {
      if (isProcedureStartLine(trimmed)) {
        inProcedure = true;
        const continues = lineEndsWithContinuation(line);
        pushOriginal(originalLineNumber, line);
        inContinuation = continues;
        if (continues) {
          procedureSignature = { lines: [line], indent: '' };
        } else {
          const info = parseProcedureHeaderInfo([line]);
          if (info) { emitProcedureEntry(info, originalLineNumber, ''); }
        }
        continue;
      }
      pushOriginal(originalLineNumber, line);
      continue;
    }

    if (isProcedureEndLine(trimmed)) {
      pushInsertedLine(`${indent}VBAdminxDebugExit`, originalLineNumber, true);
      pushOriginal(originalLineNumber, line);
      inProcedure = false;
      inContinuation = false;
      procedureSignature = undefined;
      continue;
    }

    const continuingLine = inContinuation;
    const nextContinuation = lineEndsWithContinuation(line);

    if (!continuingLine && isInstrumentableLine(trimmed)) {
      const isBreakpoint = breakpointSet.has(originalLineNumber) ? 'True' : 'False';
      const probe = `${indent}If VBAdminxDebugHit("${moduleLiteral}", ${originalLineNumber}, ${isBreakpoint}, "${endpointLiteral}"${tokenArg}) Then VBAdminxDebugNoop`;
      pushInsertedLine(probe, originalLineNumber, true);
      if (isProcedureExitLine(trimmed)) {
        pushInsertedLine(`${indent}VBAdminxDebugExit`, originalLineNumber, false);
      }
    }

    inContinuation = nextContinuation;
    pushOriginal(originalLineNumber, line);

    if (!continuingLine && !nextContinuation && !isProcedureExitLine(trimmed) && isInstrumentableLine(trimmed)) {
      emitLocalRegistrations(line, trimmed, originalLineNumber, indent);
    } else if (!continuingLine && !nextContinuation && isLocalDeclarationLine(trimmed) && !isInstrumentableLine(trimmed)) {
      emitLocalRegistrations(line, trimmed, originalLineNumber, indent);
    }
  }

  let instrumentedCode = outputLines.join(eol);
  if (hadTrailingNewline) { instrumentedCode += eol; }
  return { instrumentedCode, lineMap };
}

/**
 * 生成自包含的 VBA 标准模块 `VBAdminxDebug`：
 * - 通过 `MSXML2.XMLHTTP` 向本地调试适配器上报 paused/locals/stack/terminated；
 * - 在暂停循环中调用 `DoEvents` 与 `/poll` 轮询命令，支持 continue/next/stepIn/stepOut/stop/eval；
 * - 收到 stop 后上报 terminated 并执行 `End`，干净终止宏执行。
 */
export function buildVbeDebugHelperModule(endpointUrl: string, authToken = '', stopOnEntry = false): string {
  const endpointLiteral = escapeVbaString(endpointUrl);
  const tokenLiteral = authToken ? escapeVbaString(authToken) : '';
  const initialStepMode = stopOnEntry ? 'stepin' : 'continue';
  const code = `Option Explicit

' VBAdminx cooperative VBE debug helper module (auto-generated; do not save).
Private Const VBADMINX_DEBUG_DEFAULT_ENDPOINT As String = "${endpointLiteral}"
Private Const VBADMINX_DEBUG_DEFAULT_TOKEN As String = "${tokenLiteral}"
Private Const VBADMINX_DEBUG_INITIAL_STEP_MODE As String = "${initialStepMode}"

Public VBAdminxDebugActive As Boolean
Public VBAdminxDebugStopped As Boolean
Public VBAdminxDebugPaused As Boolean
Public VBAdminxDebugEndpoint As String
Public VBAdminxDebugSession As String
Public VBAdminxDebugStepMode As String
Public VBAdminxDebugToken As String
Private VBAdminxDebugInitialized As Boolean
Private VBAdminxDebugBreakpoints As Collection
Private VBAdminxDebugStack As Collection
Private VBAdminxDebugLocals As Collection
Private VBAdminxDebugStepDepth As Long
Private VBAdminxDebugLastPoll As Double
Private VBAdminxDebugPollSeq As Long
Private VBAdminxDebugPollErrors As Long

Public Sub VBAdminxDebugInit(ByVal endpointUrl As String, Optional ByVal sessionId As String = "", Optional ByVal breakpoints As String = "")
    VBAdminxDebugEndpoint = Trim$(endpointUrl)
    If Len(VBAdminxDebugEndpoint) = 0 Then VBAdminxDebugEndpoint = VBADMINX_DEBUG_DEFAULT_ENDPOINT
    If Len(VBAdminxDebugToken) = 0 Then VBAdminxDebugToken = VBADMINX_DEBUG_DEFAULT_TOKEN
    VBAdminxDebugSession = sessionId
    VBAdminxDebugActive = True
    VBAdminxDebugStopped = False
    VBAdminxDebugPaused = False
    VBAdminxDebugStepMode = VBADMINX_DEBUG_INITIAL_STEP_MODE
    VBAdminxDebugStepDepth = 0
    VBAdminxDebugInitialized = True
    Set VBAdminxDebugStack = New Collection
    Set VBAdminxDebugLocals = New Collection
    Set VBAdminxDebugBreakpoints = New Collection
    VBAdminxDebugLoadBreakpoints breakpoints
    VBAdminxDebugPost "/event", "{""type"":""ready"",""session"":""" & VBAdminxDebugJsonEscape(VBAdminxDebugSession) & """}"
End Sub

Private Sub VBAdminxDebugEnsureInit(ByVal endpointUrl As String)
    If VBAdminxDebugInitialized Then Exit Sub
    Dim ep As String
    ep = Trim$(endpointUrl)
    If Len(ep) = 0 Then ep = VBADMINX_DEBUG_DEFAULT_ENDPOINT
    VBAdminxDebugInit ep, "", ""
End Sub

Public Function VBAdminxDebugHit(ByVal moduleName As String, ByVal lineNo As Long, Optional ByVal isBreakpoint As Boolean = False, Optional ByVal endpointUrl As String = "", Optional ByVal authToken As String = "") As Boolean
    VBAdminxDebugHit = False
    If Len(authToken) > 0 Then VBAdminxDebugToken = authToken
    VBAdminxDebugEnsureInit endpointUrl
    If Not VBAdminxDebugActive Then Exit Function
    If VBAdminxDebugStopped Then
        VBAdminxDebugAbort
    End If
    If Len(VBAdminxDebugEndpoint) = 0 Then VBAdminxDebugEndpoint = VBADMINX_DEBUG_DEFAULT_ENDPOINT
    VBAdminxDebugPollIfDue
    If VBAdminxDebugStopped Then
        VBAdminxDebugAbort
    End If
    Dim shouldPause As Boolean
    shouldPause = isBreakpoint Or VBAdminxDebugIsBreakpoint(moduleName, lineNo)
    If Not shouldPause Then
        Select Case VBAdminxDebugStepMode
            Case "stepin"
                shouldPause = True
            Case "next"
                If VBAdminxDebugStackCount() <= VBAdminxDebugStepDepth Then shouldPause = True
            Case "stepout"
                If VBAdminxDebugStackCount() < VBAdminxDebugStepDepth Then shouldPause = True
        End Select
    End If
    If shouldPause Then
        VBAdminxDebugPause moduleName, lineNo, isBreakpoint
    End If
    If VBAdminxDebugStopped Then
        VBAdminxDebugAbort
    End If
End Function

Public Sub VBAdminxDebugNoop()
End Sub

Public Sub VBAdminxDebugEnter(ByVal moduleName As String, ByVal procedureName As String, Optional ByVal endpointUrl As String = "", Optional ByVal authToken As String = "")
    If Len(authToken) > 0 Then VBAdminxDebugToken = authToken
    VBAdminxDebugEnsureInit endpointUrl
    If VBAdminxDebugStopped Then Exit Sub
    If VBAdminxDebugStack Is Nothing Then Set VBAdminxDebugStack = New Collection
    VBAdminxDebugStack.Add moduleName & "." & procedureName
End Sub

Public Sub VBAdminxDebugExit()
    If VBAdminxDebugStack Is Nothing Then Exit Sub
    If VBAdminxDebugStack.Count > 0 Then VBAdminxDebugStack.Remove VBAdminxDebugStack.Count
End Sub

Private Function VBAdminxDebugStackCount() As Long
    If VBAdminxDebugStack Is Nothing Then Exit Function
    VBAdminxDebugStackCount = VBAdminxDebugStack.Count
End Function

Public Sub VBAdminxDebugClearLocals()
    Set VBAdminxDebugLocals = New Collection
End Sub

Public Sub VBAdminxDebugRegisterLocal(ByVal localName As String, ByVal localValue As Variant)
    VBAdminxDebugSetLocal localName, VBAdminxDebugValueToText(localValue)
End Sub

Private Sub VBAdminxDebugPause(ByVal moduleName As String, ByVal lineNo As Long, ByVal isBreakpoint As Boolean)
    Dim body As String
    Dim command As String
    VBAdminxDebugStepDepth = VBAdminxDebugStackCount()
    VBAdminxDebugPollErrors = 0
    VBAdminxDebugPaused = True
    body = "{""type"":""paused"",""module"":""" & VBAdminxDebugJsonEscape(moduleName) & """,""line"":" & CStr(lineNo) & ",""procedure"":""" & VBAdminxDebugJsonEscape(VBAdminxDebugCurrentProcedure()) & """,""breakpoint"":" & VBAdminxDebugBoolText(isBreakpoint) & ",""stack"":" & VBAdminxDebugBuildStackJson() & ",""locals"":" & VBAdminxDebugBuildLocalsJson() & "}"
    VBAdminxDebugPost "/event", body
    Do While VBAdminxDebugPaused And Not VBAdminxDebugStopped
        DoEvents
        command = VBAdminxDebugPollCommand()
        If Len(command) > 0 Then
            VBAdminxDebugHandleCommand command
        ElseIf VBAdminxDebugPollErrors >= 150 Then
            VBAdminxDebugPaused = False
            VBAdminxDebugStopped = True
            VBAdminxDebugActive = False
            End
        Else
            VBAdminxDebugSleep 20
        End If
    Loop
    VBAdminxDebugPaused = False
End Sub

Private Sub VBAdminxDebugHandleCommand(ByVal command As String)
    Dim parts() As String
    Dim verb As String
    Dim evalText As String
    parts = Split(command, "|", 3)
    If UBound(parts) < 0 Then Exit Sub
    verb = LCase$(Trim$(parts(0)))
    Select Case verb
        Case "continue"
            VBAdminxDebugStepMode = "continue"
            VBAdminxDebugStepDepth = VBAdminxDebugStackCount()
            VBAdminxDebugPaused = False
        Case "next"
            VBAdminxDebugStepMode = "next"
            VBAdminxDebugStepDepth = VBAdminxDebugStackCount()
            VBAdminxDebugPaused = False
        Case "stepin"
            VBAdminxDebugStepMode = "stepin"
            VBAdminxDebugStepDepth = VBAdminxDebugStackCount()
            VBAdminxDebugPaused = False
        Case "stepout"
            VBAdminxDebugStepMode = "stepout"
            VBAdminxDebugStepDepth = VBAdminxDebugStackCount()
            VBAdminxDebugPaused = False
        Case "stop"
            VBAdminxDebugStopped = True
            VBAdminxDebugPaused = False
            VBAdminxDebugActive = False
            VBAdminxDebugNotifyTerminated
            End
        Case "eval"
            If UBound(parts) >= 2 Then
                evalText = VBAdminxDebugEvalExpr(parts(2))
                VBAdminxDebugPost "/event", "{""type"":""evalResult"",""id"":""" & VBAdminxDebugJsonEscape(parts(1)) & """,""ok"":true,""text"":""" & VBAdminxDebugJsonEscape(evalText) & """}"
            End If
        Case "breakpoints"
            If UBound(parts) >= 1 Then
                VBAdminxDebugLoadBreakpoints parts(1)
            End If
    End Select
End Sub

Private Sub VBAdminxDebugPollIfDue()
    Dim nowTimer As Double
    Dim command As String
    nowTimer = Timer
    If nowTimer >= VBAdminxDebugLastPoll Then
        If nowTimer - VBAdminxDebugLastPoll < 0.1 Then Exit Sub
    End If
    VBAdminxDebugLastPoll = nowTimer
    command = VBAdminxDebugPollCommand()
    If Len(command) > 0 Then VBAdminxDebugHandleCommand command
End Sub

Private Sub VBAdminxDebugAbort()
    VBAdminxDebugActive = False
    VBAdminxDebugPaused = False
    VBAdminxDebugStopped = True
    VBAdminxDebugNotifyTerminated
    End
End Sub

Private Sub VBAdminxDebugNotifyTerminated()
    VBAdminxDebugPost "/event", "{""type"":""terminated""}"
End Sub

Private Function VBAdminxDebugCurrentProcedure() As String
    If VBAdminxDebugStack Is Nothing Then Exit Function
    If VBAdminxDebugStack.Count = 0 Then Exit Function
    VBAdminxDebugCurrentProcedure = CStr(VBAdminxDebugStack(VBAdminxDebugStack.Count))
End Function

Private Sub VBAdminxDebugLoadBreakpoints(ByVal breakpoints As String)
    Dim items() As String
    Dim i As Long
    If VBAdminxDebugBreakpoints Is Nothing Then Set VBAdminxDebugBreakpoints = New Collection
    Do While VBAdminxDebugBreakpoints.Count > 0
        VBAdminxDebugBreakpoints.Remove 1
    Loop
    If Len(Trim$(breakpoints)) = 0 Then Exit Sub
    items = Split(breakpoints, ",")
    For i = LBound(items) To UBound(items)
        If Len(Trim$(items(i))) > 0 Then VBAdminxDebugBreakpoints.Add LCase$(Trim$(items(i)))
    Next i
End Sub

Private Function VBAdminxDebugIsBreakpoint(ByVal moduleName As String, ByVal lineNo As Long) As Boolean
    Dim key As String
    Dim i As Long
    If VBAdminxDebugBreakpoints Is Nothing Then Exit Function
    key = LCase$(moduleName & ":" & CStr(lineNo))
    For i = 1 To VBAdminxDebugBreakpoints.Count
        If LCase$(CStr(VBAdminxDebugBreakpoints(i))) = key Then
            VBAdminxDebugIsBreakpoint = True
            Exit Function
        End If
    Next i
End Function

Private Sub VBAdminxDebugSetLocal(ByVal localName As String, ByVal localText As String)
    Dim i As Long
    Dim entry As String
    Dim eqPos As Long
    If VBAdminxDebugLocals Is Nothing Then Set VBAdminxDebugLocals = New Collection
    For i = 1 To VBAdminxDebugLocals.Count
        entry = CStr(VBAdminxDebugLocals(i))
        eqPos = InStr(entry, "=")
        If eqPos > 0 And LCase$(Left$(entry, eqPos - 1)) = LCase$(localName) Then
            VBAdminxDebugLocals.Remove i
            Exit For
        End If
    Next i
    VBAdminxDebugLocals.Add localName & "=" & localText
End Sub

Private Function VBAdminxDebugGetLocal(ByVal localName As String) As String
    Dim i As Long
    Dim entry As String
    Dim eqPos As Long
    If VBAdminxDebugLocals Is Nothing Then Exit Function
    For i = 1 To VBAdminxDebugLocals.Count
        entry = CStr(VBAdminxDebugLocals(i))
        eqPos = InStr(entry, "=")
        If eqPos > 0 Then
            If LCase$(Left$(entry, eqPos - 1)) = LCase$(localName) Then
                VBAdminxDebugGetLocal = Mid$(entry, eqPos + 1)
                Exit Function
            End If
        End If
    Next i
End Function

Private Function VBAdminxDebugHasLocal(ByVal localName As String) As Boolean
    Dim i As Long
    Dim entry As String
    Dim eqPos As Long
    If VBAdminxDebugLocals Is Nothing Then Exit Function
    For i = 1 To VBAdminxDebugLocals.Count
        entry = CStr(VBAdminxDebugLocals(i))
        eqPos = InStr(entry, "=")
        If eqPos > 0 Then
            If LCase$(Left$(entry, eqPos - 1)) = LCase$(localName) Then
                VBAdminxDebugHasLocal = True
                Exit Function
            End If
        End If
    Next i
End Function

Private Function VBAdminxDebugEvalExpr(ByVal expression As String) As String
    Dim text As String
    Dim eqPos As Long
    Dim leftName As String
    Dim rightText As String
    Dim valueText As String
    text = Trim$(expression)
    If Left$(text, 1) = "?" Then text = Trim$(Mid$(text, 2))
    If Len(text) = 0 Then Exit Function
    eqPos = VBAdminxDebugFindAssignment(text)
    If eqPos > 0 Then
        leftName = Trim$(Left$(text, eqPos - 1))
        rightText = Trim$(Mid$(text, eqPos + 1))
        If VBAdminxDebugIsIdentifier(leftName) Then
            valueText = VBAdminxDebugEvalSimple(rightText)
            If Left$(valueText, 7) = "Error: " Then
                VBAdminxDebugEvalExpr = valueText
            Else
                VBAdminxDebugSetLocal leftName, valueText
                VBAdminxDebugEvalExpr = ""
            End If
            Exit Function
        End If
    End If
    VBAdminxDebugEvalExpr = VBAdminxDebugEvalSimple(text)
End Function

Private Function VBAdminxDebugEvalSimple(ByVal text As String) As String
    Dim localValue As String
    text = Trim$(text)
    If Len(text) = 0 Then Exit Function
    If Left$(text, 1) = Chr$(34) And Right$(text, 1) = Chr$(34) And Len(text) >= 2 Then
        VBAdminxDebugEvalSimple = Replace(Mid$(text, 2, Len(text) - 2), Chr$(34) & Chr$(34), Chr$(34))
        Exit Function
    End If
    If IsNumeric(text) Then
        VBAdminxDebugEvalSimple = text
        Exit Function
    End If
    If VBAdminxDebugIsIdentifier(text) Then
        If VBAdminxDebugHasLocal(text) Then
            localValue = VBAdminxDebugGetLocal(text)
            VBAdminxDebugEvalSimple = localValue
        Else
            VBAdminxDebugEvalSimple = "Error: Variable not found: " & text
        End If
        Exit Function
    End If
    VBAdminxDebugEvalSimple = "Error: Unsupported expression in VBE helper: " & text
End Function

Private Function VBAdminxDebugFindAssignment(ByVal text As String) As Long
    Dim i As Long
    Dim ch As String
    Dim nextCh As String
    Dim prevCh As String
    Dim inString As Boolean
    Dim depth As Long
    For i = 1 To Len(text)
        ch = Mid$(text, i, 1)
        If ch = Chr$(34) Then
            If inString And i < Len(text) Then
                If Mid$(text, i + 1, 1) = Chr$(34) Then
                    i = i + 1
                Else
                    inString = False
                End If
            Else
                inString = Not inString
            End If
        ElseIf Not inString Then
            If ch = "(" Then depth = depth + 1
            If ch = ")" Then
                If depth > 0 Then depth = depth - 1
            End If
            If ch = "=" And depth = 0 Then
                prevCh = ""
                nextCh = ""
                If i > 1 Then prevCh = Mid$(text, i - 1, 1)
                If i < Len(text) Then nextCh = Mid$(text, i + 1, 1)
                If prevCh <> "<" And prevCh <> ">" And prevCh <> "!" And nextCh <> "=" Then
                    VBAdminxDebugFindAssignment = i
                    Exit Function
                End If
            End If
        End If
    Next i
End Function

Private Function VBAdminxDebugIsIdentifier(ByVal text As String) As Boolean
    Dim i As Long
    Dim ch As String
    Dim code As Long
    If Len(text) = 0 Then Exit Function
    For i = 1 To Len(text)
        ch = Mid$(text, i, 1)
        code = AscW(ch)
        If i = 1 Then
            If Not ((code >= 65 And code <= 90) Or (code >= 97 And code <= 122) Or ch = "_") Then Exit Function
        Else
            If Not ((code >= 65 And code <= 90) Or (code >= 97 And code <= 122) Or (code >= 48 And code <= 57) Or ch = "_") Then Exit Function
        End If
    Next i
    VBAdminxDebugIsIdentifier = True
End Function

Private Function VBAdminxDebugValueToText(ByVal value As Variant) As String
    On Error Resume Next
    If IsEmpty(value) Then
        VBAdminxDebugValueToText = ""
    ElseIf IsNull(value) Then
        VBAdminxDebugValueToText = "Null"
    ElseIf VarType(value) = vbBoolean Then
        If CBool(value) Then
            VBAdminxDebugValueToText = "True"
        Else
            VBAdminxDebugValueToText = "False"
        End If
    Else
        VBAdminxDebugValueToText = CStr(value)
    End If
End Function

Private Function VBAdminxDebugBoolText(ByVal flag As Boolean) As String
    If flag Then
        VBAdminxDebugBoolText = "true"
    Else
        VBAdminxDebugBoolText = "false"
    End If
End Function

Private Function VBAdminxDebugBuildStackJson() As String
    Dim result As String
    Dim i As Long
    result = "["
    If Not VBAdminxDebugStack Is Nothing Then
        For i = 1 To VBAdminxDebugStack.Count
            If i > 1 Then result = result & ","
            result = result & Chr$(34) & VBAdminxDebugJsonEscape(CStr(VBAdminxDebugStack(i))) & Chr$(34)
        Next i
    End If
    VBAdminxDebugBuildStackJson = result & "]"
End Function

Private Function VBAdminxDebugBuildLocalsJson() As String
    Dim result As String
    Dim i As Long
    Dim entry As String
    Dim eqPos As Long
    result = "["
    If Not VBAdminxDebugLocals Is Nothing Then
        For i = 1 To VBAdminxDebugLocals.Count
            entry = CStr(VBAdminxDebugLocals(i))
            eqPos = InStr(entry, "=")
            If i > 1 Then result = result & ","
            If eqPos > 0 Then
                result = result & "{""name"":""" & VBAdminxDebugJsonEscape(Left$(entry, eqPos - 1)) & """,""value"":""" & VBAdminxDebugJsonEscape(Mid$(entry, eqPos + 1)) & """}"
            Else
                result = result & "{""name"":""" & VBAdminxDebugJsonEscape(entry) & """,""value"":""""}"
            End If
        Next i
    End If
    VBAdminxDebugBuildLocalsJson = result & "]"
End Function

Private Function VBAdminxDebugJsonEscape(ByVal value As String) As String
    Dim i As Long
    Dim ch As String
    Dim code As Long
    Dim result As String
    For i = 1 To Len(value)
        ch = Mid$(value, i, 1)
        code = AscW(ch)
        If ch = "\\" Then
            result = result & "\\\\"
        ElseIf code = 34 Then
            result = result & "\\" & Chr$(34)
        ElseIf code = 13 Then
            result = result & "\\r"
        ElseIf code = 10 Then
            result = result & "\\n"
        ElseIf code = 9 Then
            result = result & "\\t"
        ElseIf code < 32 Then
            result = result & "\\u" & Right$("0000" & Hex$(code), 4)
        Else
            result = result & ch
        End If
    Next i
    VBAdminxDebugJsonEscape = result
End Function

Private Sub VBAdminxDebugPost(ByVal path As String, ByVal body As String)
    Dim http As Object
    If Len(VBAdminxDebugEndpoint) = 0 Then Exit Sub
    On Error Resume Next
    Set http = CreateObject("MSXML2.XMLHTTP")
    If http Is Nothing Then Set http = CreateObject("MSXML2.XMLHTTP.6.0")
    If http Is Nothing Then Exit Sub
    http.Open "POST", VBAdminxDebugEndpoint & path, False
    http.setRequestHeader "Content-Type", "application/json"
    If Len(VBAdminxDebugToken) > 0 Then http.setRequestHeader "X-VBAdminx-Debug-Token", VBAdminxDebugToken
    http.send body
    On Error GoTo 0
End Sub

Private Function VBAdminxDebugPollCommand() As String
    Dim http As Object
    If Len(VBAdminxDebugEndpoint) = 0 Then Exit Function
    On Error Resume Next
    Set http = CreateObject("MSXML2.XMLHTTP")
    If http Is Nothing Then Set http = CreateObject("MSXML2.XMLHTTP.6.0")
    If http Is Nothing Then Exit Function
    On Error GoTo Failed
    VBAdminxDebugPollSeq = VBAdminxDebugPollSeq + 1
    http.Open "GET", VBAdminxDebugEndpoint & "/poll?session=" & VBAdminxDebugUrlEncode(VBAdminxDebugSession) & "&token=" & VBAdminxDebugUrlEncode(VBAdminxDebugToken) & "&seq=" & CStr(VBAdminxDebugPollSeq), False
    http.setRequestHeader "Cache-Control", "no-cache"
    http.send
    If http.Status = 0 Then
        VBAdminxDebugPollErrors = VBAdminxDebugPollErrors + 1
        Exit Function
    End If
    VBAdminxDebugPollErrors = 0
    If http.Status = 200 Then VBAdminxDebugPollCommand = http.responseText
    Exit Function
Failed:
    VBAdminxDebugPollErrors = VBAdminxDebugPollErrors + 1
    VBAdminxDebugPollCommand = ""
End Function

Private Sub VBAdminxDebugSleep(ByVal milliseconds As Long)
    Dim untilTime As Double
    untilTime = Timer + (milliseconds / 1000#)
    Do While Timer < untilTime
        DoEvents
    Loop
End Sub

Private Function VBAdminxDebugUrlEncode(ByVal text As String) As String
    Dim i As Long
    Dim ch As String
    Dim code As Long
    Dim result As String
    For i = 1 To Len(text)
        ch = Mid$(text, i, 1)
        code = AscW(ch)
        If (code >= 48 And code <= 57) Or (code >= 65 And code <= 90) Or (code >= 97 And code <= 122) Or ch = "-" Or ch = "_" Or ch = "." Then
            result = result & ch
        Else
            result = result & "%" & Right$("0" & Hex$(code), 2)
        End If
    Next i
    VBAdminxDebugUrlEncode = result
End Function
`;
  return code.replace(/\r?\n/g, '\r\n');
}
