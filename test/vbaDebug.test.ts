import assert from 'node:assert/strict';
import test from 'node:test';
import {
  VbaRuntime,
  buildVbeDebugHelperModule,
  findProcedureAtLine,
  instrumentModuleForVbeDebug,
  type VbaExecutionStop,
  type VbaRuntimeEvent,
} from '../src/debug/vbaRuntime';
import type { VbeBridgeTransport, VbeComponentCodeResult, VbeMacroResult, VbeProjectInfo } from '../src/vbe/types';

class MockEventEmitter<T> {
  private readonly listeners = new Set<(value: T) => void>();
  readonly event = (listener: (value: T) => void): { dispose(): void } => {
    this.listeners.add(listener);
    return { dispose: () => { this.listeners.delete(listener); } };
  };

  fire(value: T): void {
    for (const listener of [...this.listeners]) { listener(value); }
  }

  dispose(): void {
    this.listeners.clear();
  }
}

type VscodeStub = {
  files: Map<string, string>;
  module: Record<string, unknown>;
};

let vscodeStub: VscodeStub | undefined;
let vscodeLoaderPatched = false;
let adapterModule: typeof import('../src/debug/vbaDebugAdapter') | undefined;

function ensureVscodeStub(): VscodeStub {
  if (!vscodeStub) {
    const files = new Map<string, string>();
    const normalize = (value: string): string => value.replace(/\\/g, '/').toLowerCase();
    const makeUri = (scheme: string, fsPath: string, raw?: string): Record<string, unknown> => ({
      scheme,
      fsPath,
      path: fsPath.replace(/\\/g, '/'),
      authority: '',
      query: '',
      fragment: '',
      toString: () => raw ?? `file:///${fsPath.replace(/\\/g, '/')}`,
      with: () => makeUri(scheme, fsPath, raw),
    });
    const module: Record<string, unknown> = {
      EventEmitter: MockEventEmitter,
      window: { activeTextEditor: undefined },
      workspace: {
        textDocuments: [] as unknown[],
        openTextDocument: async (uri: { fsPath?: string; path?: string }) => {
          const content = files.get(normalize(String(uri.fsPath ?? uri.path ?? '')));
          if (content === undefined) { throw new Error('File not found'); }
          return { getText: () => content, uri, fileName: uri.fsPath };
        },
        fs: {
          readFile: async (uri: { fsPath?: string; path?: string }) => {
            const content = files.get(normalize(String(uri.fsPath ?? uri.path ?? '')));
            if (content === undefined) { throw new Error('File not found'); }
            return new TextEncoder().encode(content);
          },
        },
      },
      Uri: {
        file: (fsPath: string) => makeUri('file', fsPath),
        parse: (text: string) => (/^vbe:/i.test(text) ? makeUri('vbe', text, text) : makeUri('file', text)),
      },
    };
    vscodeStub = { files, module };
  }
  if (!vscodeLoaderPatched) {
    const moduleLoader = require('node:module') as {
      _load: (request: string, parent: unknown, isMain: boolean) => unknown;
    };
    const originalLoad = moduleLoader._load;
    moduleLoader._load = function (request: string, parent: unknown, isMain: boolean): unknown {
      if (request === 'vscode') { return vscodeStub?.module; }
      return originalLoad.call(moduleLoader, request, parent, isMain);
    };
    vscodeLoaderPatched = true;
  }
  return vscodeStub;
}

async function loadAdapterModule(): Promise<typeof import('../src/debug/vbaDebugAdapter')> {
  ensureVscodeStub();
  const loaded = adapterModule
    ?? (require('../src/debug/vbaDebugAdapter') as typeof import('../src/debug/vbaDebugAdapter'));
  adapterModule = loaded;
  return loaded;
}

async function waitFor(predicate: () => boolean, timeoutMs = 1000, label = 'condition'): Promise<void> {
  const start = Date.now();
  while (!predicate()) {
    if (Date.now() - start > timeoutMs) { throw new Error(`Timed out waiting for ${label}`); }
    await new Promise<void>(resolve => setTimeout(resolve, 5));
  }
}

function dispatchDap(
  session: { handleMessage(message: unknown): void },
  seq: number,
  command: string,
  args: Record<string, unknown> = {},
): void {
  session.handleMessage({ seq, type: 'request', command, arguments: args });
}

function collectOutput(runtime: VbaRuntime): string[] {
  const chunks: string[] = [];
  runtime.onEvent((event: VbaRuntimeEvent) => {
    if (event.type === 'output') { chunks.push(event.text); }
  });
  return chunks;
}

const MAIN_MODULE = `Option Explicit

Sub Main()
    Dim total As Long
    Dim i As Long
    Dim arr As Variant
    Dim item As Variant
    Dim parts As Variant
    total = 0
    For i = 1 To 5 Step 2
        total = total + i
    Next i
    Debug.Print "total="; total
    If total = 9 Then
        Debug.Print "nine"
    Else
        Debug.Print "other"
    End If
    Select Case total
        Case 0 To 5
            Debug.Print "low"
        Case 6, 9
            Debug.Print "match"
        Case Is > 10
            Debug.Print "high"
        Case Else
            Debug.Print "else"
    End Select
    arr = Array(1, 2, 3)
    For Each item In arr
        Debug.Print item;
    Next item
    Debug.Print ""
    Debug.Print AddNumbers(2, 3)
    Debug.Print Mid$("abcdef", 2, 3); "|"; UCase$("x"); "|"; Len("abc"); "|"; InStr("abcabc", "c")
    parts = Split("a,b,c", ",")
    Debug.Print parts(1)
End Sub

Function AddNumbers(ByVal a As Long, ByVal b As Long) As Long
    AddNumbers = a + b
End Function
`;

test('VbaRuntime 执行 Sub/Function/For/If/Select/Debug.Print', () => {
  const runtime = new VbaRuntime();
  const output = collectOutput(runtime);
  runtime.addModule('ModuleMain', MAIN_MODULE);
  const stop = runtime.start('Main');
  assert.equal(stop.reason, 'completed');
  const text = output.join('');
  const lines = text.trimEnd().split('\n').map(line => line.trimEnd());
  assert.ok(lines.includes('total=9'), text);
  assert.ok(lines.includes('nine'), text);
  assert.ok(lines.includes('match'), text);
  assert.ok(lines.includes('123'), text);
  assert.ok(lines.includes('5'), text);
  assert.ok(lines.includes('bcd|X|3|3'), text);
  assert.ok(lines.includes('b'), text);
});

test('VbaRuntime 支持 Do/While/For Each 与 ByRef', () => {
  const runtime = new VbaRuntime();
  const output = collectOutput(runtime);
  runtime.addModule('Loops', `Option Explicit

Sub Main()
    Dim i As Long
    Dim s As String
    i = 3
    Do While i > 0
        s = s & CStr(i)
        i = i - 1
    Loop
    While Len(s) < 5
        s = s & "x"
    Wend
    Debug.Print s
    Bump i
    Debug.Print i
End Sub

Sub Bump(ByRef value As Long)
    value = value + 10
End Sub
`);
  const stop = runtime.start('Main');
  assert.equal(stop.reason, 'completed');
  const text = output.join('');
  assert.match(text, /321xx/);
  assert.match(text, /10/);
});

test('VbaRuntime 断点、单步、调用栈、变量读取与修改', () => {
  const runtime = new VbaRuntime();
  const output = collectOutput(runtime);
  runtime.addModule('Module1', `Option Explicit

Sub Main()
    Dim x As Long
    x = 1
    x = DoubleIt(x)
    Debug.Print x
End Sub

Function DoubleIt(ByVal n As Long) As Long
    Dim result As Long
    result = n * 2
    DoubleIt = result
End Function

Sub Bump(ByRef value As Long)
    value = value + 1
End Sub
`);
  // 第 5 行：x = 1
  const bp = runtime.setBreakpoints('Module1', [5]);
  assert.equal(bp.length, 1);
  assert.equal(bp[0]!.verified, true);

  const first = runtime.start('Main');
  assert.equal(first.reason, 'breakpoint');
  assert.equal(first.line, 5);
  assert.equal(runtime.getState(), 'paused');

  let stack = runtime.getStackTrace();
  assert.equal(stack.length, 1);
  assert.equal(stack[0]!.name, 'Main');
  assert.equal(stack[0]!.line, 5);
  const mainFrameId = stack[0]!.id;

  const scopes = runtime.getScopes(mainFrameId);
  assert.equal(scopes[0]!.name, 'Locals');
  let vars = runtime.getVariables(scopes[0]!.variablesReference);
  let xVar = vars.find(item => item.name.toLowerCase() === 'x');
  assert.ok(xVar);
  assert.equal(xVar!.value, '0');

  // 修改变量
  const updated = runtime.setVariable(scopes[0]!.variablesReference, 'x', '10');
  assert.equal(updated.value, '10');
  vars = runtime.getVariables(scopes[0]!.variablesReference);
  assert.equal(vars.find(item => item.name.toLowerCase() === 'x')!.value, '10');

  // Step Over 执行 x = 1 -> 停到下一行
  const stepOver = runtime.stepOver();
  assert.equal(stepOver.reason, 'step');
  assert.equal(stepOver.line, 6);
  vars = runtime.getVariables(scopes[0]!.variablesReference);
  assert.equal(vars.find(item => item.name.toLowerCase() === 'x')!.value, '1');

  // 再次改成 10，Step Into 进入 DoubleIt
  runtime.setVariable(scopes[0]!.variablesReference, 'x', '10');
  const stepInto = runtime.stepInto();
  assert.equal(stepInto.reason, 'step');
  assert.equal(stepInto.procedure, 'DoubleIt');
  assert.equal(stepInto.line, 11);

  stack = runtime.getStackTrace();
  assert.equal(stack.length, 2);
  assert.equal(stack[0]!.name, 'DoubleIt');
  assert.equal(stack[1]!.name, 'Main');

  // DoubleIt 参数 n = 10
  const doubleScopes = runtime.getScopes(stack[0]!.id);
  const doubleVars = runtime.getVariables(doubleScopes[0]!.variablesReference);
  const nVar = doubleVars.find(item => item.name.toLowerCase() === 'n');
  assert.ok(nVar);
  assert.equal(nVar!.value, '10');

  // Step Over 在函数内逐步执行
  const inner1 = runtime.stepOver();
  assert.equal(inner1.reason, 'step');
  assert.equal(inner1.line, 12);
  const inner2 = runtime.stepOver();
  assert.equal(inner2.reason, 'step');
  assert.equal(inner2.line, 13);

  // Step Out 回到 Main 第 7 行之前，x 已变为 20
  const stepOut = runtime.stepOut();
  assert.equal(stepOut.reason, 'step');
  assert.equal(stepOut.line, 7);
  assert.equal(stepOut.procedure, 'Main');
  stack = runtime.getStackTrace();
  assert.equal(stack.length, 1);
  assert.equal(stack[0]!.name, 'Main');

  // Immediate Window
  const q1 = runtime.evaluateImmediate('? x + 1', stack[0]!.id);
  assert.equal(q1.result, '21');
  const assign = runtime.evaluateImmediate('x = 42', stack[0]!.id);
  assert.equal(assign.result, '');
  assert.equal(runtime.evaluateImmediate('? x', stack[0]!.id).result, '42');
  const fnCall = runtime.evaluateImmediate('DoubleIt(5)', stack[0]!.id);
  assert.equal(fnCall.result, '10');
  const subCall = runtime.evaluateImmediate('Bump x', stack[0]!.id);
  assert.equal(subCall.result, '');
  assert.equal(runtime.evaluateImmediate('? x', stack[0]!.id).result, '43');
  const debugPrint = runtime.evaluateImmediate('Debug.Print x', stack[0]!.id);
  assert.equal(debugPrint.result, '43');
  assert.equal(debugPrint.emittedOutput, true);

  // 继续执行完毕，打印修改后的 x
  const stoppedAt = runtime.continue();
  assert.equal(stoppedAt.reason, 'completed');
  assert.match(output.join(''), /43/);
});

test('VbaRuntime Step Over 跳过过程调用体', () => {
  const runtime = new VbaRuntime();
  const output = collectOutput(runtime);
  runtime.addModule('Module1', `Sub Main()
    Dim x As Long
    x = 1
    x = DoubleIt(x)
    Debug.Print x
End Sub

Function DoubleIt(ByVal n As Long) As Long
    DoubleIt = n * 2
End Function
`);
  runtime.setBreakpoints('Module1', [4]);
  const hit = runtime.start('Main');
  assert.equal(hit.reason, 'breakpoint');
  assert.equal(hit.line, 4);
  const over = runtime.stepOver();
  assert.equal(over.reason, 'step');
  assert.equal(over.line, 5);
  const stack = runtime.getStackTrace();
  assert.equal(stack.length, 1);
  assert.equal(stack[0]!.name, 'Main');
  const done = runtime.continue();
  assert.equal(done.reason, 'completed');
  assert.match(output.join(''), /2/);
});

test('VbaRuntime 表达式、内建函数与 MsgBox 输出事件', () => {
  const runtime = new VbaRuntime();
  const output = collectOutput(runtime);
  runtime.addModule('Exprs', `Option Explicit
Sub Main()
    Debug.Print 2 + 3 * 4; "|"; (2 + 3) * 4; "|"; 7 \\ 2; "|"; 7 Mod 3; "|"; 2 ^ 3
    Debug.Print "a" & "b"; "|"; 3 = 3; "|"; 2 <> 3; "|"; 2 < 3; "|"; Not False; "|"; True And False; "|"; True Or False; "|"; True Xor True
    Debug.Print "abc" Like "a*"; "|"; "a1" Like "a#"
    Debug.Print Len("abc"); "|"; Left("abcdef", 2); "|"; Right("abcdef", 2); "|"; Mid("abcdef", 2, 3); "|"; InStr("abcabc", "c")
    Debug.Print Replace("a-b-c", "-", "+"); "|"; Trim("  x  "); "|"; LCase("AbC"); "|"; UCase("AbC")
    Debug.Print CStr(12); "|"; CInt("12"); "|"; CLng(2.6); "|"; CDbl("1.5"); "|"; CBool(1)
    Debug.Print IsNumeric("12"); "|"; IsNumeric("abc"); "|"; IsEmpty(Empty); "|"; Abs(-5); "|"; Int(-1.2)
    Debug.Print Round(2.5); "|"; Round(1.5); "|"; Format(3.14159, "0.00"); "|"; Format(1234.5, "#,##0.00")
    Debug.Print LBound(Array(10, 20)); "|"; UBound(Array(10, 20)); "|"; Join(Array("a", "b"), ",")
    MsgBox "hello", vbOKOnly, "Title"
End Sub
`);
  const stop = runtime.start('Main');
  assert.equal(stop.reason, 'completed');
  const lines = output.join('').split('\n').map(line => line.trimEnd());
  assert.ok(lines.includes('14|20|3|1|8'), output.join(''));
  assert.ok(lines.includes('ab|True|True|True|True|False|True|False'), output.join(''));
  assert.ok(lines.includes('True|True'), output.join(''));
  assert.ok(lines.includes('3|ab|ef|bcd|3'), output.join(''));
  assert.ok(lines.includes('a+b+c|x|abc|ABC'), output.join(''));
  assert.ok(lines.includes('12|12|3|1.5|True'), output.join(''));
  assert.ok(lines.includes('True|False|True|5|-2'), output.join(''));
  assert.ok(lines.includes('2|2|3.14|1,234.50'), output.join(''));
  assert.ok(lines.includes('0|1|a,b'), output.join(''));
  assert.ok(output.some(chunk => chunk.includes('[MsgBox] hello (Title)')));
});

test('VbaRuntime 单行 If、Exit For/Function、Do Until 与 Select Else', () => {
  const runtime = new VbaRuntime();
  const output = collectOutput(runtime);
  runtime.addModule('Control', `Option Explicit
Sub Main()
    Dim total As Long
    Dim i As Long
    For i = 1 To 10
        If i = 3 Then Exit For
        total = total + i
    Next i
    Do Until total >= 10
        total = total + 1
    Loop
    Debug.Print total
    If total = 10 Then Debug.Print "ten" Else Debug.Print "other"
    If total = 10 Then Debug.Print "single"
    If total < 5 Then
        Debug.Print "lt5"
    ElseIf total = 10 Then
        Debug.Print "eq10"
    Else
        Debug.Print "gt10"
    End If
    Select Case total
        Case 1, 2
            Debug.Print "small"
        Case Else
            Debug.Print "else-branch"
    End Select
    Debug.Print Twice(4)
End Sub

Function Twice(ByVal n As Long) As Long
    If n > 0 Then
        Twice = n * 2
        Exit Function
    End If
    Twice = -1
End Function
`);
  const stop = runtime.start('Main');
  assert.equal(stop.reason, 'completed');
  const lines = output.join('').split('\n').map(line => line.trimEnd());
  assert.ok(lines.includes('10'), output.join(''));
  assert.ok(lines.includes('ten'), output.join(''));
  assert.ok(lines.includes('single'), output.join(''));
  assert.ok(lines.includes('eq10'), output.join(''));
  assert.ok(lines.includes('else-branch'), output.join(''));
  assert.ok(lines.includes('8'), output.join(''));
});

test('VbaRuntime 分片推进与 pause()、stopOnEntry', () => {
  const runtime = new VbaRuntime();
  runtime.addModule('PauseMod', `Sub Main()
    Dim i As Long
    For i = 1 To 5
        i = i
    Next i
End Sub
`);
  runtime.setBreakpoints('PauseMod', [3]);
  const hit = runtime.start('Main');
  assert.equal(hit.reason, 'breakpoint');
  assert.equal(hit.line, 3);
  runtime.beginResume('continue');
  const running = runtime.pump(1);
  assert.equal(running.reason, 'running');
  runtime.pause();
  const paused = runtime.pump(10);
  assert.equal(paused.reason, 'pause');
  assert.equal(paused.line, 4);
  const done = runtime.continue();
  assert.equal(done.reason, 'completed');

  const entry = runtime.start('Main', true);
  assert.equal(entry.reason, 'entry');
  assert.equal(runtime.getStackTrace().length, 1);
});

test('VbaRuntime 多模块调用、Const、Set/TypeName、Exit Do 与 Option Compare Text', () => {
  const runtime = new VbaRuntime();
  const output = collectOutput(runtime);
  runtime.addModules([
    {
      name: 'MainMod',
      code: `Option Explicit
Public Const BASE_VALUE As Long = 10
Sub Main()
    Dim x As Long
    Dim y As Long
    Dim obj As Variant
    Do
        x = x + 1
        If x = 3 Then Exit Do
    Loop
    Debug.Print Helper.Add(BASE_VALUE, x)
    Set obj = Nothing
    Debug.Print TypeName(obj)
    y = Helper.Add(1, 2)
    Helper.Bump y
    Debug.Print y
End Sub
`,
    },
    {
      name: 'Helper',
      code: `Option Compare Text
Option Explicit
Function Add(ByVal a As Long, ByVal b As Long) As Long
    Add = a + b
End Function
Sub Bump(ByRef value As Long)
    value = value + 5
End Sub
Sub CompareTextDemo()
    Debug.Print "abc" = "ABC"
End Sub
`,
    },
  ]);
  let stop = runtime.start('Main');
  assert.equal(stop.reason, 'completed');
  const lines = output.join('').split('\n').map(line => line.trimEnd());
  assert.ok(lines.includes('13'), output.join(''));
  assert.ok(lines.includes('Nothing'), output.join(''));
  assert.ok(lines.includes('8'), output.join(''));
  output.length = 0;
  stop = runtime.start('Helper.CompareTextDemo');
  assert.equal(stop.reason, 'completed');
  assert.match(output.join(''), /True/);
});

test('VbaRuntime Option Explicit 报错与异常栈', () => {
  const runtime = new VbaRuntime();
  const output = collectOutput(runtime);
  runtime.addModule('ErrMod', `Option Explicit
Sub Main()
    undeclared = 1
End Sub
`);
  const stop = runtime.start('Main');
  assert.equal(stop.reason, 'exception');
  assert.match(stop.text ?? '', /Variable not defined: undeclared/);
  assert.ok(output.join('').includes('Error:'));
  const stack = runtime.getStackTrace();
  assert.equal(stack[0]?.name, 'Main');
  assert.equal(stack[0]?.line, 3);
  const done = runtime.continue();
  assert.equal(done.reason, 'completed');
});

test('VbaRuntime 空闲 Immediate 赋值持久化与 findProcedureAtLine VBE 头偏移', () => {
  const runtime = new VbaRuntime();
  runtime.addModule('Idle', `Sub Main()
End Sub
`);
  assert.equal(runtime.evaluateImmediate('x = 42').result, '');
  assert.equal(runtime.evaluateImmediate('? x + 1').result, '43');
  assert.equal(runtime.evaluateImmediate('Print "ok"').emittedOutput, true);

  const code = [
    'VERSION 1.0 CLASS',
    'BEGIN',
    '  MultiUse = -1',
    'END',
    'Attribute VB_Name = "ModHeader"',
    'Option Explicit',
    '',
    'Sub First()',
    'End Sub',
    '',
    'Function Second()',
    'End Function',
    '',
  ].join('\r\n');
  assert.equal(findProcedureAtLine(code, 8), 'First');
  assert.equal(findProcedureAtLine(code, 11), 'Second');
  assert.equal(findProcedureAtLine(code, 6), undefined);
});

test('instrumentModuleForVbeDebug 保留原代码、签名、注释与续行', () => {
  const original = [
    'Attribute VB_Name = "Module1"',
    'Option Explicit',
    "' keep this comment",
    'Public Sub Main()',
    '    Dim x As Long',
    '    x = 1',
    '    If x > 0 Then',
    '        Debug.Print x',
    '    Else',
    '        Debug.Print "no"',
    '    End If',
    'End Sub',
    '',
    'Public Function Add( _',
    '    ByVal a As Long, _',
    '    ByVal b As Long) As Long',
    '    Add = a + b',
    'End Function',
    '',
  ].join('\r\n');

  const result = instrumentModuleForVbeDebug(
    original,
    'Module1',
    [6, 8],
    'http://127.0.0.1:4321',
  );
  const lines = result.instrumentedCode.split('\r\n');
  assert.ok(result.instrumentedCode.endsWith('\r\n'));
  // 原行全部按序保留，且只在可执行行前插入探针
  const inserted = new Set(result.lineMap.insertedLines);
  const originalLines = original.split('\r\n');
  const keptLines = lines.filter((_line, index) => !inserted.has(index + 1));
  assert.deepEqual(keptLines, originalLines);

  const probeLines = lines.filter((line, index) => inserted.has(index + 1));
  const hitProbes = probeLines.filter(line => line.includes('VBAdminxDebugHit('));
  assert.equal(hitProbes.length, 5);
  for (const probe of hitProbes) {
    assert.match(probe, /^\s*If VBAdminxDebugHit\("Module1", \d+, (?:True|False), "http:\/\/127\.0\.0\.1:4321"\) Then VBAdminxDebugNoop$/);
  }
  assert.equal(result.lineMap.insertedLines.length, probeLines.length);
  assert.ok(probeLines.some(line => line.includes('VBAdminxDebugEnter "Module1", "Main"')));
  assert.ok(probeLines.some(line => line.includes('VBAdminxDebugRegisterLocal "x", x')));
  assert.ok(probeLines.some(line => line.includes('VBAdminxDebugEnter "Module1", "Add"')));
  assert.ok(probeLines.some(line => line.includes('VBAdminxDebugRegisterLocal "a", a')));
  assert.ok(probeLines.some(line => line.includes('VBAdminxDebugRegisterLocal "b", b')));
  assert.equal(probeLines.filter(line => line.trim() === 'VBAdminxDebugExit').length, 2);

  // 原始行 6/7/8/10/17 可执行；6 与 8 标记为断点
  assert.ok(probeLines.some(line => line.includes('"Module1", 6, True,')));
  assert.ok(probeLines.some(line => line.includes('"Module1", 8, True,')));
  assert.ok(probeLines.some(line => line.includes('"Module1", 7, False,')));
  assert.ok(probeLines.some(line => line.includes('"Module1", 10, False,')));
  assert.ok(probeLines.some(line => line.includes('"Module1", 17, False,')));

  // 签名、注释、续行保持原样
  assert.ok(lines.includes('Public Sub Main()'));
  assert.ok(lines.includes("' keep this comment"));
  assert.ok(lines.includes('Public Function Add( _'));
  assert.ok(lines.includes('    ByVal a As Long, _'));
  assert.ok(lines.includes('    ByVal b As Long) As Long'));

  // lineMap 双向映射正确
  const totalOriginal = originalLines.length - 1; // 末尾换行产生一个空元素
  let previous = 0;
  for (const [instrumentedText, originalText] of Object.entries(result.lineMap.instrumentedToOriginal)) {
    const instrumentedLine = Number(instrumentedText);
    assert.ok(instrumentedLine >= previous);
    previous = instrumentedLine;
    assert.ok(originalText >= 1 && originalText <= totalOriginal);
  }
  for (let line = 1; line <= totalOriginal; line += 1) {
    const instrumented = result.lineMap.originalToInstrumented[line];
    assert.ok(instrumented !== undefined, `missing mapping for original line ${line}`);
    if (inserted.has(instrumented)) {
      assert.equal(result.lineMap.instrumentedToOriginal[instrumented], line);
    } else {
      assert.equal(lines[instrumented - 1], originalLines[line - 1]);
    }
  }
});

test('instrumentModuleForVbeDebug 不破坏不含末尾换行的代码且端点/模块名引号转义', () => {
  const original = 'Sub Main()\n    MsgBox "x"\n    Exit Sub\nEnd Sub';
  const result = instrumentModuleForVbeDebug(original, 'Mo"dule', [], 'http://127.0.0.1:1/?q="a"');
  assert.ok(!result.instrumentedCode.endsWith('\n'));
  const lines = result.instrumentedCode.split('\n');
  const inserted = new Set(result.lineMap.insertedLines);
  assert.deepEqual(lines.filter((_line, index) => !inserted.has(index + 1)), original.split('\n'));
  assert.equal(result.lineMap.insertedLines.length, 5);
  assert.match(result.instrumentedCode, /VBAdminxDebugHit\("Mo""dule", 2, False, "http:\/\/127\.0\.0\.1:1\/\?q=""a"""\)/);
  assert.match(result.instrumentedCode, /VBAdminxDebugHit\("Mo""dule", 3, False,/);
  assert.match(result.instrumentedCode, /VBAdminxDebugEnter "Mo""dule", "Main", "http:\/\/127\.0\.0\.1:1\/\?q=""a"""/);
  assert.equal(lines.filter(line => line.trim() === 'VBAdminxDebugExit').length, 2);
});

test('instrumentModuleForVbeDebug 生成 Enter/Exit/RegisterLocal 并支持 token 与 stopOnEntry 辅助模块', () => {
  const original = [
    'Public Sub Main()',
    '    Dim total As Long',
    '    total = 1',
    '    Exit Sub',
    '    total = 2',
    'End Sub',
    '',
    'Public Function Add(ByVal a As Long, ByVal b As Long) As Long',
    '    Add = a + b',
    'End Function',
  ].join('\n');
  const instrumented = instrumentModuleForVbeDebug(original, 'Module1', [], 'http://127.0.0.1:9', 'session-secret-token');
  const lines = instrumented.instrumentedCode.split('\n');
  assert.ok(lines.some(line => line.includes('VBAdminxDebugEnter "Module1", "Main", "http://127.0.0.1:9", "session-secret-token"')));
  assert.ok(lines.some(line => line.includes('VBAdminxDebugEnter "Module1", "Add", "http://127.0.0.1:9", "session-secret-token"')));
  assert.ok(lines.some(line => line.includes('VBAdminxDebugRegisterLocal "a", a')));
  assert.ok(lines.some(line => line.includes('VBAdminxDebugRegisterLocal "b", b')));
  assert.ok(lines.some(line => line.includes('VBAdminxDebugRegisterLocal "total", total')));
  assert.ok(lines.some(line => line.includes('VBAdminxDebugRegisterLocal "Add", Add')));
  // Main: Exit Sub + End Sub；Add: End Function
  assert.equal(lines.filter(line => line.trim() === 'VBAdminxDebugExit').length, 3);
  assert.ok(lines.some(line => line.includes('VBAdminxDebugHit("Module1", 4, False, "http://127.0.0.1:9", "session-secret-token")')));

  const helper = buildVbeDebugHelperModule('http://127.0.0.1:9', 'session-secret-token', true);
  assert.match(helper, /Private Const VBADMINX_DEBUG_DEFAULT_TOKEN As String = "session-secret-token"/);
  assert.match(helper, /Private Const VBADMINX_DEBUG_INITIAL_STEP_MODE As String = "stepin"/);
  assert.match(helper, /VBAdminxDebugStepMode = VBADMINX_DEBUG_INITIAL_STEP_MODE/);
  assert.match(helper, /X-VBAdminx-Debug-Token/);
  assert.match(helper, /& "&token=" & VBAdminxDebugUrlEncode\(VBAdminxDebugToken\)/);
  assert.match(helper, /Case "next"[\s\S]*?VBAdminxDebugStackCount\(\) <= VBAdminxDebugStepDepth/);
  assert.match(helper, /Case "stepout"[\s\S]*?VBAdminxDebugStackCount\(\) < VBAdminxDebugStepDepth/);
});

test('buildVbeDebugHelperModule 生成自包含协作式 VBE 辅助模块', () => {
  const code = buildVbeDebugHelperModule('http://127.0.0.1:5555');
  assert.match(code, /^Option Explicit/);
  assert.match(code, /Private Const VBADMINX_DEBUG_DEFAULT_ENDPOINT As String = "http:\/\/127\.0\.0\.1:5555"/);
  assert.match(code, /Public Function VBAdminxDebugHit\(ByVal moduleName As String, ByVal lineNo As Long/);
  assert.match(code, /MSXML2\.XMLHTTP/);
  assert.match(code, /DoEvents/);
  assert.match(code, /Do While VBAdminxDebugPaused And Not VBAdminxDebugStopped/);
  assert.match(code, /Public Sub VBAdminxDebugInit\(/);
  assert.match(code, /Public Sub VBAdminxDebugEnter\(/);
  assert.match(code, /Public Sub VBAdminxDebugRegisterLocal\(/);
  assert.match(code, /Case "continue"/);
  assert.match(code, /Case "stop"[\s\S]*?VBAdminxDebugNotifyTerminated[\s\S]*?\bEnd\b/);
  assert.match(code, /Case "eval"[\s\S]*?VBAdminxDebugEvalExpr/);
  assert.ok(!code.includes('${'));
});

test('VbaRuntime beginStart 可分片泵送并在长循环中响应 pause', () => {
  const runtime = new VbaRuntime();
  runtime.addModule('Spin', `Sub Main()
    Dim i As Long
    Do
        i = i + 1
    Loop
End Sub
`);
  runtime.beginStart('Main');
  const first = runtime.pump(50);
  assert.equal(first.reason, 'running');
  assert.equal(runtime.getState(), 'running');
  runtime.pause();
  let stop: VbaExecutionStop | undefined;
  for (let i = 0; i < 20; i += 1) {
    const result = runtime.pump(50);
    if (result.reason !== 'running') {
      stop = result;
      break;
    }
  }
  assert.ok(stop);
  assert.equal(stop!.reason, 'pause');
  assert.equal(runtime.getState(), 'paused');
  runtime.cancel();
});

class FakeVbeDebugTransport {
  readonly setCalls: Array<{ component: string; code: string }> = [];
  readonly removed: string[] = [];
  failRestoreOnce = false;
  runMacroStarted = false;
  readonly projects: VbeProjectInfo[];

  constructor(private readonly originalModuleCode: string) {
    this.projects = [{
      name: 'Book1',
      fileName: 'Book1.xlsm',
      protection: 0,
      references: [],
      components: [{
        name: 'Module1',
        kind: 'class',
        vbeType: 2,
        lineCount: originalModuleCode.split(/\r?\n/).length,
        procedures: [],
      }],
    }];
  }

  async listProjects(): Promise<VbeProjectInfo[]> {
    return this.projects;
  }

  async getComponentCode(_project: string, component: string): Promise<VbeComponentCodeResult> {
    if (component.toLowerCase() !== 'module1') { throw new Error(`Unknown component: ${component}`); }
    return {
      project: 'Book1',
      component: 'Module1',
      kind: 'class',
      vbeType: 2,
      code: this.originalModuleCode,
      codeHash: 'orig',
    };
  }

  async setComponentCode(_project: string, component: string, code: string): Promise<{ codeHash: string }> {
    if (this.failRestoreOnce && component.toLowerCase() === 'module1' && code === this.originalModuleCode) {
      this.failRestoreOnce = false;
      throw new Error('simulated restore failure');
    }
    this.setCalls.push({ component, code });
    return { codeHash: `h${this.setCalls.length}` };
  }

  async addComponent(_project: string, kind: 'standard' | 'class' | 'document' | 'form', name?: string): Promise<{
    name: string; kind: 'standard' | 'class' | 'document' | 'form'; vbeType: number; lineCount: number;
  }> {
    return { name: name ?? 'VBAdminxDebug', kind, vbeType: 1, lineCount: 0 };
  }

  async removeComponent(_project: string, component: string): Promise<void> {
    this.removed.push(component);
  }

  async runMacro(): Promise<VbeMacroResult> {
    this.runMacroStarted = true;
    return new Promise<VbeMacroResult>(() => { /* 保持宏运行，直到测试结束 */ });
  }
}

test('VbaDebugSession 离线长循环异步泵送并响应 pause/disconnect', async () => {
  const { VbaDebugSession } = await loadAdapterModule();
  const session: any = new VbaDebugSession();
  const messages: any[] = [];
  session.onDidSendMessage((message: any) => messages.push(message));
  const code = ['Sub Main()', '    Dim i As Long', '    Do', '        i = i + 1', '    Loop', 'End Sub'].join('\n');
  dispatchDap(session, 1, 'launch', {
    type: 'vba',
    request: 'launch',
    name: 'offline-spin',
    procedure: 'Main',
    modules: [{ name: 'SpinMod', code }],
  });
  await waitFor(() => messages.some(message => message.type === 'event' && message.event === 'initialized'), 500, 'initialized');
  dispatchDap(session, 2, 'configurationDone', {});
  await waitFor(() => Boolean(session.runtime), 500, 'runtime created');
  await new Promise<void>(resolve => setTimeout(resolve, 15));

  const pauseSent = Date.now();
  dispatchDap(session, 3, 'pause', {});
  assert.ok(messages.some(message => message.type === 'response' && message.request_seq === 3 && message.success));
  await waitFor(
    () => messages.some(message => message.type === 'event' && message.event === 'stopped' && message.body?.reason === 'pause'),
    500,
    'pause stopped event',
  );
  assert.ok(Date.now() - pauseSent < 500);

  const disconnectStart = Date.now();
  dispatchDap(session, 4, 'disconnect', {});
  await waitFor(() => messages.some(message => message.type === 'response' && message.request_seq === 4 && message.success), 500, 'disconnect response');
  assert.ok(Date.now() - disconnectStart < 500);
  session.dispose();
});

test('VbaDebugSession 支持 launch.breakpoints 数组', async () => {
  const { VbaDebugSession } = await loadAdapterModule();
  const session: any = new VbaDebugSession();
  const messages: any[] = [];
  session.onDidSendMessage((message: any) => messages.push(message));
  const code = ['Sub Main()', '    Dim x As Long', '    x = 1', '    Debug.Print x', 'End Sub'].join('\n');
  dispatchDap(session, 1, 'launch', {
    type: 'vba',
    request: 'launch',
    name: 'offline-breakpoints',
    procedure: 'Main',
    modules: [{ name: 'ArgMod', code }],
    breakpoints: [{ component: 'ArgMod', line: 3 }],
  });
  await waitFor(() => messages.some(message => message.type === 'event' && message.event === 'initialized'), 500, 'initialized');
  dispatchDap(session, 2, 'configurationDone', {});
  await waitFor(
    () => messages.some(message => message.type === 'event' && message.event === 'stopped' && message.body?.reason === 'breakpoint'),
    500,
    'breakpoint stopped event',
  );
  dispatchDap(session, 3, 'stackTrace', { threadId: 1 });
  await waitFor(() => messages.some(message => message.type === 'response' && message.request_seq === 3), 500, 'stackTrace response');
  const stackResponse = messages.find(message => message.type === 'response' && message.request_seq === 3);
  assert.equal(stackResponse.body.stackFrames[0].line, 3);
  session.dispose();
});

test('VbaDebugAdapter VBE HTTP 鉴权、头部行偏移映射与清理失败重试', async () => {
  const { VbaDebugSession } = await loadAdapterModule();
  const stub = ensureVscodeStub();
  const localPath = 'C:\\fake\\Module1.cls';
  const localCode = [
    'VERSION 1.0 CLASS',
    'BEGIN',
    '  MultiUse = -1',
    'END',
    'Attribute VB_Name = "Module1"',
    'Option Explicit',
    'Sub Main()',
    '    Dim x As Long',
    '    x = 1',
    '    Debug.Print x',
    'End Sub',
  ].join('\r\n');
  stub.files.set(localPath.replace(/\\/g, '/').toLowerCase(), localCode);
  const bodyCode = [
    'Option Explicit',
    'Sub Main()',
    '    Dim x As Long',
    '    x = 1',
    '    Debug.Print x',
    'End Sub',
  ].join('\r\n');
  const fake = new FakeVbeDebugTransport(bodyCode);
  const session: any = new VbaDebugSession({ transport: fake as unknown as VbeBridgeTransport });
  const messages: any[] = [];
  session.onDidSendMessage((message: any) => messages.push(message));

  dispatchDap(session, 1, 'launch', {
    type: 'vba',
    request: 'launch',
    name: 'vbe-test',
    project: 'Book1',
    component: 'Module1',
    procedure: 'Main',
  });
  await waitFor(() => messages.some(message => message.type === 'event' && message.event === 'initialized'), 500, 'initialized');
  dispatchDap(session, 2, 'setBreakpoints', {
    source: { path: localPath },
    breakpoints: [{ line: 9 }],
  });
  await waitFor(() => messages.some(message => message.type === 'response' && message.request_seq === 2), 500, 'setBreakpoints response');
  dispatchDap(session, 3, 'configurationDone', {});
  await waitFor(() => Boolean(session.vbeActive) && Boolean(session.vbeEndpointUrl), 1500, 'VBE start');

  const instrumentedModule = fake.setCalls.find(call => call.component === 'Module1');
  assert.ok(instrumentedModule);
  // 本地第 9 行（x = 1）对应 VBE 正文第 4 行
  assert.ok(instrumentedModule!.code.includes('VBAdminxDebugHit("Module1", 4, True,'), instrumentedModule!.code);
  assert.ok(instrumentedModule!.code.includes('VBAdminxDebugEnter "Module1", "Main"'));
  const helperModule = fake.setCalls.find(call => call.component === 'VBAdminxDebug');
  assert.ok(helperModule);
  const token = String(session.vbeAuthToken);
  assert.ok(token.length >= 32);
  assert.ok(helperModule!.code.includes(token));
  const endpoint = String(session.vbeEndpointUrl);

  const beforeUnauthorized = messages.length;
  const unauthorizedPoll = await fetch(`${endpoint}/poll`);
  assert.equal(unauthorizedPoll.status, 401);
  const wrongTokenPoll = await fetch(`${endpoint}/poll?token=wrong-token`);
  assert.equal(wrongTokenPoll.status, 401);
  const unauthorizedEvent = await fetch(`${endpoint}/event`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ type: 'paused', module: 'Module1', line: 4 }),
  });
  assert.equal(unauthorizedEvent.status, 401);
  await new Promise<void>(resolve => setTimeout(resolve, 20));
  assert.ok(!messages.slice(beforeUnauthorized).some(message => message.type === 'event' && message.event === 'stopped'));

  const authorizedPoll = await fetch(`${endpoint}/poll?token=${encodeURIComponent(token)}`);
  assert.equal(authorizedPoll.status, 204);
  const authorizedEvent = await fetch(`${endpoint}/event`, {
    method: 'POST',
    headers: { 'content-type': 'application/json', 'X-VBAdminx-Debug-Token': token },
    body: JSON.stringify({ type: 'paused', module: 'Module1', line: 4, procedure: 'Main', locals: [], stack: [] }),
  });
  assert.equal(authorizedEvent.status, 200);
  await waitFor(() => messages.some(message => message.type === 'event' && message.event === 'stopped'), 500, 'stopped event');

  dispatchDap(session, 4, 'stackTrace', { threadId: 1 });
  await waitFor(() => messages.some(message => message.type === 'response' && message.request_seq === 4), 500, 'stackTrace response');
  const stackResponse = messages.find(message => message.type === 'response' && message.request_seq === 4);
  // VBE 正文第 4 行 + 5 行头 = 本地第 9 行
  assert.equal(stackResponse.body.stackFrames[0].line, 9);

  fake.failRestoreOnce = true;
  dispatchDap(session, 5, 'disconnect', {});
  await new Promise<void>(resolve => setTimeout(resolve, 20));
  const terminatedEvent = await fetch(`${endpoint}/event`, {
    method: 'POST',
    headers: { 'content-type': 'application/json', 'X-VBAdminx-Debug-Token': token },
    body: JSON.stringify({ type: 'terminated' }),
  });
  assert.equal(terminatedEvent.status, 200);
  await waitFor(() => messages.some(message => message.type === 'response' && message.request_seq === 5), 1000, 'disconnect response');
  assert.ok(messages.some(message => message.type === 'event' && message.event === 'output' && String(message.body?.output ?? '').includes('恢复 VBE 模块 Module1 失败')));
  assert.equal(session.vbeOriginalComponents.has('Module1'), true);
  assert.equal(session.vbeCleanupPromise, undefined);

  dispatchDap(session, 6, 'disconnect', {});
  await waitFor(() => messages.some(message => message.type === 'response' && message.request_seq === 6), 1000, 'second disconnect response');
  assert.equal(session.vbeOriginalComponents.size, 0);
  const restored = fake.setCalls.filter(call => call.component === 'Module1').at(-1);
  assert.equal(restored?.code, bodyCode);
  session.dispose();
});

test('VbaDebugSession 离线启动盘符路径时可加载同目录兄弟模块用于立即窗口求值', async () => {
  const { mkdtempSync, rmSync, writeFileSync } = await import('node:fs');
  const os = await import('node:os');
  const pathMod = await import('node:path');
  const dir = mkdtempSync(pathMod.join(os.tmpdir(), 'vbadminx-debug-siblings-'));
  try {
    const callerPath = pathMod.join(dir, 'Caller.bas');
    const demoPath = pathMod.join(dir, 'Demo.bas');
    const callerCode = 'Option Explicit\nPublic Sub Main()\n  Dim x As Long\n  x = AddNumbers(2, 3)\nEnd Sub';
    const demoCode = 'Option Explicit\nPublic Function AddNumbers(ByVal a As Long, ByVal b As Long) As Long\n  AddNumbers = a + b\nEnd Function';
    writeFileSync(callerPath, callerCode, 'utf8');
    writeFileSync(demoPath, demoCode, 'utf8');

    const stub = ensureVscodeStub();
    stub.files.set(callerPath.replace(/\\/g, '/').toLowerCase(), callerCode);
    stub.files.set(demoPath.replace(/\\/g, '/').toLowerCase(), demoCode);
    const { VbaDebugSession } = await loadAdapterModule();
    const session = new VbaDebugSession();
    const messages: Array<Record<string, any>> = [];
    session.onDidSendMessage((msg: unknown) => messages.push(msg as Record<string, any>));

    dispatchDap(session, 1, 'initialize', {});
    dispatchDap(session, 2, 'launch', { program: callerPath, procedure: 'Main', stopOnEntry: true });
    dispatchDap(session, 3, 'configurationDone', {});

    await waitFor(() => messages.some(message => message.type === 'event' && message.event === 'stopped'), 1000, 'stopped at entry');
    dispatchDap(session, 4, 'evaluate', { expression: '? AddNumbers(3, 4)', context: 'repl' });
    await waitFor(() => messages.some(message => message.type === 'response' && message.request_seq === 4), 1000, 'evaluate response');

    const evalResp = messages.find(message => message.type === 'response' && message.request_seq === 4);
    assert.equal(evalResp?.success, true);
    assert.equal(evalResp?.body?.result, '7');

    dispatchDap(session, 5, 'disconnect', {});
    await waitFor(() => messages.some(message => message.type === 'response' && message.request_seq === 5), 1000, 'disconnect response');
    session.dispose();
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('VbaDebugSession 在 transport.listProjects() 返回空数组时 launch 回退到离线调试', async () => {
  const { VbaDebugSession } = await loadAdapterModule();
  const emptyTransport = new FakeVbeDebugTransport('Option Explicit');
  emptyTransport.projects.length = 0;
  const session: any = new VbaDebugSession({ transport: emptyTransport as unknown as VbeBridgeTransport });
  const messages: Array<Record<string, any>> = [];
  session.onDidSendMessage((msg: unknown) => messages.push(msg as Record<string, any>));

  const code = ['Option Explicit', 'Public Sub Main()', '    Dim x As Long', '    x = 42', 'End Sub'].join('\n');
  dispatchDap(session, 1, 'initialize', {});
  dispatchDap(session, 2, 'launch', {
    type: 'vba',
    request: 'launch',
    name: 'offline-fallback',
    procedure: 'Main',
    stopOnEntry: true,
    modules: [{ name: 'FallbackMod', code }],
  });
  await waitFor(() => messages.some(message => message.type === 'event' && message.event === 'initialized'), 500, 'initialized');
  dispatchDap(session, 3, 'configurationDone', {});
  await waitFor(() => messages.some(message => message.type === 'event' && message.event === 'stopped' && message.body?.reason === 'entry'), 1000, 'entry stop');

  dispatchDap(session, 4, 'stackTrace', { threadId: 1 });
  await waitFor(() => messages.some(message => message.type === 'response' && message.request_seq === 4), 500, 'stackTrace response');
  const stackResp = messages.find(message => message.type === 'response' && message.request_seq === 4);
  assert.ok(Array.isArray(stackResp?.body?.stackFrames) && stackResp.body.stackFrames.length > 0);

  dispatchDap(session, 5, 'disconnect', {});
  await waitFor(() => messages.some(message => message.type === 'response' && message.request_seq === 5), 500, 'disconnect response');
  session.dispose();
});

test('VbaDebugSession 在无可用 VBE 工程时 attach 给出错误并终止', async () => {
  const { VbaDebugSession } = await loadAdapterModule();
  const emptyTransport = new FakeVbeDebugTransport('Option Explicit');
  emptyTransport.projects.length = 0;
  const session: any = new VbaDebugSession({ transport: emptyTransport as unknown as VbeBridgeTransport });
  const messages: Array<Record<string, any>> = [];
  session.onDidSendMessage((msg: unknown) => messages.push(msg as Record<string, any>));

  dispatchDap(session, 1, 'initialize', {});
  dispatchDap(session, 2, 'attach', {
    type: 'vba',
    request: 'attach',
    name: 'attach-empty',
    procedure: 'Main',
  });
  await waitFor(() => messages.some(message => message.type === 'event' && message.event === 'initialized'), 500, 'initialized');
  dispatchDap(session, 3, 'configurationDone', {});
  await waitFor(() => messages.some(message => message.type === 'event' && message.event === 'terminated'), 1000, 'terminated event');
  assert.ok(messages.some(message => message.type === 'event' && message.event === 'output' && String(message.body?.output ?? '').includes('无法附着到 VBE')));
  session.dispose();
});
