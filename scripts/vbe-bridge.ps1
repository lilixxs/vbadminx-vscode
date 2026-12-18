# VBAdminx VBE COM bridge worker
# Persistent PowerShell 5.1 (STA) worker speaking UTF-8 NDJSON on stdin/stdout.
# Request:  {"id":<any>,"command":"<name>","params":{...}}
# Response: {"id":<any>,"ok":true,"result":...} | {"id":<any>,"ok":false,"error":{"message":"...","type":"..."}}
# This file is intentionally ASCII-only so Windows PowerShell 5.1 parses it correctly
# without depending on a UTF-8 BOM. Localized strings live in C# unicode escapes.

$ErrorActionPreference = 'Stop'

$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
[Console]::InputEncoding = $utf8NoBom
[Console]::OutputEncoding = $utf8NoBom
$OutputEncoding = $utf8NoBom

Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName Microsoft.VisualBasic

$bridgeSource = @'
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.VisualBasic;

public class VbeProcedureInfo
{
    public string name;
    public string kind;
    public int startLine;
    public int lineCount;
}

public class VbeSerializedValue
{
    public string typeName;
    public string text;
}

public class WindowCaptureData
{
    public long hwnd;
    public string title;
    public int width;
    public int height;
    public string pngBase64;
}

public static class VbeNative
{
    [StructLayout(LayoutKind.Sequential)]
    private struct RECT
    {
        public int Left;
        public int Top;
        public int Right;
        public int Bottom;
    }

    private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

    [DllImport("user32.dll")]
    private static extern bool PrintWindow(IntPtr hwnd, IntPtr hdcBlt, uint nFlags);
    [DllImport("user32.dll")]
    private static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);
    [DllImport("user32.dll")]
    private static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter, int X, int Y, int cx, int cy, uint uFlags);
    [DllImport("user32.dll")]
    private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
    [DllImport("user32.dll")]
    private static extern bool BringWindowToTop(IntPtr hWnd);
    [DllImport("user32.dll")]
    private static extern bool SetForegroundWindow(IntPtr hWnd);
    [DllImport("user32.dll")]
    private static extern bool IsWindow(IntPtr hWnd);
    [DllImport("user32.dll")]
    private static extern bool IsWindowVisible(IntPtr hWnd);
    [DllImport("user32.dll")]
    private static extern bool IsIconic(IntPtr hWnd);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetWindowText(IntPtr hWnd, StringBuilder lpString, int nMaxCount);
    [DllImport("user32.dll")]
    private static extern IntPtr GetWindowDC(IntPtr hWnd);
    [DllImport("user32.dll")]
    private static extern int ReleaseDC(IntPtr hWnd, IntPtr hDC);
    [DllImport("user32.dll")]
    private static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);
    [DllImport("user32.dll")]
    private static extern bool EnumChildWindows(IntPtr hWndParent, EnumWindowsProc lpEnumFunc, IntPtr lParam);
    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);
    [DllImport("gdi32.dll")]
    private static extern bool BitBlt(IntPtr hdcDest, int nXDest, int nYDest, int nWidth, int nHeight, IntPtr hdcSrc, int nXSrc, int nYSrc, int dwRop);

    // ---------------------------------------------------------------------
    // COM late binding (no Office PIA dependency)
    // ---------------------------------------------------------------------

    private static bool IsRetryableComBusy(Exception ex)
    {
        COMException com = ex as COMException;
        if (com == null) return false;
        int hr = com.ErrorCode;
        return hr == unchecked((int)0x80010001) || hr == unchecked((int)0x8001010A);
    }

    private static object InvokeMemberRetry(object target, string name, BindingFlags flags, object[] args)
    {
        for (int attempt = 0; attempt < 20; attempt++)
        {
            try
            {
                return target.GetType().InvokeMember(name, flags, null, target, args);
            }
            catch (TargetInvocationException ex)
            {
                Exception inner = ex.InnerException ?? ex;
                if (attempt < 19 && IsRetryableComBusy(inner))
                {
                    System.Threading.Thread.Sleep(100);
                    continue;
                }
                throw inner;
            }
            catch (COMException ex)
            {
                if (attempt < 19 && IsRetryableComBusy(ex))
                {
                    System.Threading.Thread.Sleep(100);
                    continue;
                }
                throw;
            }
        }
        return null;
    }

    public static object Get(object target, string name)
    {
        if (target == null) throw new InvalidOperationException("COM target is null while getting " + name);
        return InvokeMemberRetry(target, name, BindingFlags.GetProperty, null);
    }

    public static object GetWithArgs(object target, string name, params object[] args)
    {
        if (target == null) throw new InvalidOperationException("COM target is null while getting " + name);
        if (args == null) args = new object[0];
        Exception firstError;
        try
        {
            return InvokeMemberRetry(target, name, BindingFlags.GetProperty, args);
        }
        catch (Exception ex)
        {
            firstError = ex;
        }
        try
        {
            return InvokeMemberRetry(target, name, BindingFlags.InvokeMethod, args);
        }
        catch (Exception)
        {
            throw firstError;
        }
    }

    public static void Set(object target, string name, object value)
    {
        if (target == null) throw new InvalidOperationException("COM target is null while setting " + name);
        InvokeMemberRetry(target, name, BindingFlags.SetProperty, new object[] { value });
    }

    public static object Call(object target, string name, params object[] args)
    {
        if (target == null) throw new InvalidOperationException("COM target is null while calling " + name);
        if (args == null) args = new object[0];
        return InvokeMemberRetry(target, name, BindingFlags.InvokeMethod, args);
    }

    public static string ComTypeName(object target)
    {
        if (target == null) return "Nothing";
        try { return Information.TypeName(target); }
        catch { return target.GetType().Name; }
    }

    public static string ToText(object value)
    {
        if (value == null || Convert.IsDBNull(value)) return "";
        if (value is string) return (string)value;
        if (value is bool) return ((bool)value) ? "True" : "False";
        if (value is double || value is float || value is decimal)
        {
            return Convert.ToString(value, CultureInfo.InvariantCulture);
        }
        try { return Convert.ToString(value, CultureInfo.InvariantCulture); }
        catch { return ""; }
    }

    public static object RunMacro(object excel, string macroName, object[] args)
    {
        if (excel == null) throw new InvalidOperationException("Excel application is not connected");
        if (args == null) args = new object[0];
        object[] invokeArgs = new object[1 + args.Length];
        invokeArgs[0] = macroName;
        Array.Copy(args, 0, invokeArgs, 1, args.Length);
        try
        {
            return excel.GetType().InvokeMember("Run", BindingFlags.InvokeMethod, null, excel, invokeArgs);
        }
        catch (TargetInvocationException ex)
        {
            throw ex.InnerException;
        }
    }

    private static Exception UnwrapException(Exception ex)
    {
        Exception cur = ex;
        int guard = 0;
        while (cur != null && cur.InnerException != null && guard < 16)
        {
            string typeName = cur.GetType().Name;
            bool wrapper = cur is TargetInvocationException || cur is AggregateException
                || typeName == "MethodInvocationException" || typeName == "RuntimeException"
                || typeName == "ActionPreferenceStopException" || typeName == "ParameterBindingException";
            if (!wrapper) break;
            cur = cur.InnerException;
            guard++;
        }
        return cur;
    }

    public static int VbaErrorNumber(Exception ex)
    {
        Exception inner = UnwrapException(ex);
        if (inner == null) return 0;
        COMException com = inner as COMException;
        if (com != null)
        {
            int hr = com.ErrorCode;
            if ((hr & unchecked((int)0xFFFF0000)) == unchecked((int)0x800A0000))
            {
                return hr & 0xFFFF;
            }
            return hr;
        }
        return inner.HResult;
    }

    public static string VbaErrorDescription(Exception ex)
    {
        Exception inner = UnwrapException(ex);
        if (inner == null) return "";
        return inner.Message ?? "";
    }

    // ---------------------------------------------------------------------
    // Hashing, header stripping and procedure discovery
    // ---------------------------------------------------------------------

    public static string Hash16(string text)
    {
        if (text == null) text = "";
        string normalized = text.Replace("\r\n", "\n").TrimEnd();
        using (SHA256 sha = SHA256.Create())
        {
            byte[] bytes = sha.ComputeHash(Encoding.UTF8.GetBytes(normalized));
            StringBuilder sb = new StringBuilder(16);
            for (int i = 0; i < 8; i++) sb.Append(bytes[i].ToString("x2"));
            return sb.ToString();
        }
    }

    public static bool IsEquivalentStoredCode(string expectedBody, string storedCode)
    {
        string expNorm = Regex.Replace(expectedBody ?? "", @"\s+", "");
        string stoNorm = Regex.Replace(storedCode ?? "", @"\s+", "");
        if (expNorm.Length == 0) return stoNorm.Length == 0;
        if (stoNorm.Length == 0) return false;
        return string.Equals(expNorm, stoNorm, StringComparison.OrdinalIgnoreCase);
    }

    public static string StripHeaders(string text)
    {
        if (text == null) return "";
        string eol = text.Contains("\r\n") ? "\r\n" : "\n";
        string[] lines = Regex.Split(text, "\r?\n");
        int index = 0;
        if (index < lines.Length && Regex.IsMatch(lines[index].Trim(), @"^VERSION\s+\d+(?:\.\d+)?(?:\s+CLASS)?\s*$", RegexOptions.IgnoreCase))
        {
            index++;
        }
        int beginDepth = 0;
        while (index < lines.Length)
        {
            string trimmed = lines[index].Trim();
            if (trimmed.Length == 0)
            {
                int lookahead = index + 1;
                while (lookahead < lines.Length && lines[lookahead].Trim().Length == 0) lookahead++;
                string nextTrimmed = lookahead < lines.Length ? lines[lookahead].Trim() : "";
                if (Regex.IsMatch(nextTrimmed, @"^(?:BEGIN\b|Attribute\s+VB_)", RegexOptions.IgnoreCase))
                {
                    index = lookahead;
                    continue;
                }
                break;
            }
            if (beginDepth == 0 && Regex.IsMatch(trimmed, @"^BEGIN\b", RegexOptions.IgnoreCase))
            {
                beginDepth = 1;
                index++;
                continue;
            }
            if (beginDepth > 0)
            {
                if (Regex.IsMatch(trimmed, @"^(?:BEGIN|BEGINPROPERTY)\b", RegexOptions.IgnoreCase)) beginDepth++;
                else if (Regex.IsMatch(trimmed, @"^(?:END|ENDPROPERTY)\b", RegexOptions.IgnoreCase)) beginDepth--;
                index++;
                continue;
            }
            if (Regex.IsMatch(trimmed, @"^MULTIUSE\s*=", RegexOptions.IgnoreCase))
            {
                index++;
                continue;
            }
            if (Regex.IsMatch(trimmed, @"^Attribute\s+VB_", RegexOptions.IgnoreCase))
            {
                index++;
                continue;
            }
            break;
        }
        if (index >= lines.Length) return "";
        StringBuilder sb = new StringBuilder();
        for (int i = index; i < lines.Length; i++)
        {
            if (i > index) sb.Append(eol);
            sb.Append(lines[i]);
        }
        return sb.ToString();
    }

    public static VbeProcedureInfo[] GetProcedures(object codeModule, string code)
    {
        List<VbeProcedureInfo> result = new List<VbeProcedureInfo>();
        if (string.IsNullOrEmpty(code)) return result.ToArray();
        string[] lines = Regex.Split(code, "\r?\n");
        Regex decl = new Regex(@"^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?(Sub|Function|Property)\s+(?:(Get|Let|Set)\s+)?([A-Za-z_][A-Za-z0-9_]*)\b", RegexOptions.IgnoreCase);
        for (int i = 0; i < lines.Length; i++)
        {
            Match m = decl.Match(lines[i]);
            if (!m.Success) continue;
            string declKind = m.Groups[1].Value.ToLowerInvariant();
            string accessor = m.Groups[2].Success ? m.Groups[2].Value.ToLowerInvariant() : "";
            string name = m.Groups[3].Value;
            string outKind = declKind == "property" ? "property" : (declKind == "sub" ? "sub" : "function");
            int lineNo = i + 1;
            int start = lineNo;
            int count = 0;
            bool matched = false;
            int[] procKinds;
            if (declKind == "property")
            {
                if (accessor == "get") procKinds = new int[] { 1, 0, 2, 3 };
                else if (accessor == "let") procKinds = new int[] { 2, 0, 1, 3 };
                else if (accessor == "set") procKinds = new int[] { 3, 0, 1, 2 };
                else procKinds = new int[] { 0, 1, 2, 3 };
            }
            else
            {
                procKinds = new int[] { 0, 1, 2, 3 };
            }
            if (codeModule != null)
            {
                foreach (int pk in procKinds)
                {
                    try
                    {
                        object[] callArgs = new object[] { lineNo, pk };
                        object r = codeModule.GetType().InvokeMember("ProcOfLine", BindingFlags.InvokeMethod, null, codeModule, callArgs);
                        string proc = Convert.ToString(r);
                        if (!string.IsNullOrEmpty(proc) && string.Equals(proc, name, StringComparison.OrdinalIgnoreCase))
                        {
                            try
                            {
                                object s = codeModule.GetType().InvokeMember("ProcStartLine", BindingFlags.InvokeMethod, null, codeModule, new object[] { proc, pk });
                                object c = codeModule.GetType().InvokeMember("ProcCountLines", BindingFlags.InvokeMethod, null, codeModule, new object[] { proc, pk });
                                start = Convert.ToInt32(s);
                                count = Convert.ToInt32(c);
                                matched = true;
                            }
                            catch
                            {
                                matched = false;
                            }
                            break;
                        }
                    }
                    catch
                    {
                        // Fall back to lexical scanning below.
                    }
                }
            }
            if (!matched)
            {
                string endPattern = declKind == "sub" ? @"^\s*End\s+Sub\b" : (declKind == "function" ? @"^\s*End\s+Function\b" : @"^\s*End\s+Property\b");
                int endLine = lines.Length;
                for (int j = i + 1; j < lines.Length; j++)
                {
                    if (Regex.IsMatch(lines[j], endPattern, RegexOptions.IgnoreCase))
                    {
                        endLine = j + 1;
                        break;
                    }
                }
                start = lineNo;
                count = Math.Max(1, endLine - i);
            }
            VbeProcedureInfo info = new VbeProcedureInfo();
            info.name = name;
            info.kind = outKind;
            info.startLine = start;
            info.lineCount = count;
            result.Add(info);
        }
        return result.ToArray();
    }

    public static string ProgIdForControlType(string typeName)
    {
        if (string.IsNullOrEmpty(typeName)) return null;
        string t = typeName.Trim();
        if (t.IndexOf('.') >= 0) return t;
        switch (t.ToLowerInvariant())
        {
            case "commandbutton": return "Forms.CommandButton.1";
            case "textbox": return "Forms.TextBox.1";
            case "label": return "Forms.Label.1";
            case "listbox": return "Forms.ListBox.1";
            case "combobox": return "Forms.ComboBox.1";
            case "checkbox": return "Forms.CheckBox.1";
            case "optionbutton": return "Forms.OptionButton.1";
            case "togglebutton": return "Forms.ToggleButton.1";
            case "frame": return "Forms.Frame.1";
            case "image": return "Forms.Image.1";
            case "scrollbar": return "Forms.ScrollBar.1";
            case "spinbutton": return "Forms.SpinButton.1";
            case "tabstrip": return "Forms.TabStrip.1";
            case "multipage": return "Forms.MultiPage.1";
            case "refedit": return "Forms.RefEdit.1";
            default: return "Forms." + t + ".1";
        }
    }

    // ---------------------------------------------------------------------
    // Value serialization
    // ---------------------------------------------------------------------

    private static string FormatArray(Array a)
    {
        if (a == null) return "";
        List<string> parts = new List<string>();
        foreach (object item in a)
        {
            if (item == null || Convert.IsDBNull(item))
            {
                parts.Add("Null");
            }
            else if (item is Array)
            {
                parts.Add(FormatArray((Array)item));
            }
            else
            {
                string itn = ComTypeName(item);
                if (itn == "Range" || itn == "Worksheet" || itn == "Workbook") parts.Add("<" + itn + ">");
                else if (item is bool) parts.Add(((bool)item) ? "True" : "False");
                else
                {
                    try { parts.Add(Convert.ToString(item, CultureInfo.InvariantCulture)); }
                    catch { parts.Add("<" + itn + ">"); }
                }
            }
        }
        return "[" + string.Join(", ", parts.ToArray()) + "]";
    }

    public static VbeSerializedValue SerializeValue(object value)
    {
        VbeSerializedValue r = new VbeSerializedValue();
        if (value == null || Convert.IsDBNull(value))
        {
            r.typeName = "Nothing";
            r.text = "Nothing";
            return r;
        }
        string tn = ComTypeName(value);
        r.typeName = tn;
        if (value is Array)
        {
            r.text = FormatArray((Array)value);
            return r;
        }
        if (tn == "Empty") { r.text = ""; return r; }
        if (tn == "Null") { r.text = "Null"; return r; }
        if (tn == "Boolean") { r.text = Convert.ToBoolean(value) ? "True" : "False"; return r; }
        if (tn == "Range")
        {
            try
            {
                int count;
                try { count = Convert.ToInt32(Get(value, "CountLarge")); }
                catch { count = Convert.ToInt32(Get(value, "Count")); }
                if (count == 1)
                {
                    r.text = ToText(Get(value, "Value"));
                }
                else
                {
                    object addr = GetWithArgs(value, "Address", false, false);
                    object vals = Get(value, "Value");
                    Array arr = vals as Array;
                    r.text = ToText(addr) + " = " + (arr != null ? FormatArray(arr) : ToText(vals));
                }
                return r;
            }
            catch
            {
                r.text = "<Range>";
                return r;
            }
        }
        if (value is string)
        {
            r.text = (string)value;
            return r;
        }
        if (value is double || value is float || value is decimal)
        {
            r.text = Convert.ToString(value, CultureInfo.InvariantCulture);
            return r;
        }
        try { r.text = Convert.ToString(value, CultureInfo.InvariantCulture); }
        catch { r.text = "<" + tn + ">"; }
        return r;
    }

    // ---------------------------------------------------------------------
    // Win32 window capture / placement
    // ---------------------------------------------------------------------

    private static string GetTitle(IntPtr hwnd)
    {
        StringBuilder sb = new StringBuilder(512);
        GetWindowText(hwnd, sb, sb.Capacity);
        return sb.ToString();
    }

    public static int ProcessIdFromHwnd(IntPtr hwnd)
    {
        if (hwnd == IntPtr.Zero) return 0;
        uint pid;
        GetWindowThreadProcessId(hwnd, out pid);
        return unchecked((int)pid);
    }

    public static long FindWindowByTitle(string titlePart, int processId)
    {
        if (string.IsNullOrEmpty(titlePart)) return 0;
        long found = 0;
        EnumWindows(delegate(IntPtr h, IntPtr l)
        {
            if (!IsWindowVisible(h)) return true;
            string title = GetTitle(h);
            if (title.IndexOf(titlePart, StringComparison.OrdinalIgnoreCase) >= 0)
            {
                uint wpid;
                GetWindowThreadProcessId(h, out wpid);
                if (processId == 0 || unchecked((int)wpid) == processId)
                {
                    found = h.ToInt64();
                    return false;
                }
            }
            return true;
        }, IntPtr.Zero);
        return found;
    }

    public static long FindChildWindowByTitle(IntPtr parent, string titlePart)
    {
        if (parent == IntPtr.Zero || string.IsNullOrEmpty(titlePart)) return 0;
        long found = 0;
        EnumChildWindows(parent, delegate(IntPtr h, IntPtr l)
        {
            if (!IsWindowVisible(h)) return true;
            string title = GetTitle(h);
            if (!string.IsNullOrEmpty(title) && title.IndexOf(titlePart, StringComparison.OrdinalIgnoreCase) >= 0)
            {
                found = h.ToInt64();
                return false;
            }
            return true;
        }, IntPtr.Zero);
        return found;
    }

    public static void EnsureVisible(IntPtr hwnd)
    {
        if (hwnd == IntPtr.Zero) throw new InvalidOperationException("Invalid window handle");
        if (!IsWindow(hwnd)) throw new InvalidOperationException("Window handle is no longer valid");
        if (IsIconic(hwnd)) ShowWindow(hwnd, 9);
        else ShowWindow(hwnd, 5);
    }

    public static void ShowAndFocus(IntPtr hwnd)
    {
        EnsureVisible(hwnd);
        BringWindowToTop(hwnd);
        SetForegroundWindow(hwnd);
    }

    public static void DockWindow(IntPtr hwnd, int x, int y, int width, int height)
    {
        EnsureVisible(hwnd);
        const uint flags = 0x0004 | 0x0010 | 0x0040; // SWP_NOZORDER | SWP_NOACTIVATE | SWP_SHOWWINDOW
        if (!SetWindowPos(hwnd, IntPtr.Zero, x, y, width, height, flags))
        {
            throw new InvalidOperationException("SetWindowPos failed");
        }
    }

    public static WindowCaptureData CaptureWindow(IntPtr hwnd)
    {
        if (hwnd == IntPtr.Zero || !IsWindow(hwnd)) throw new InvalidOperationException("Invalid window handle");
        RECT rect;
        if (!GetWindowRect(hwnd, out rect)) throw new InvalidOperationException("GetWindowRect failed");
        int width = rect.Right - rect.Left;
        int height = rect.Bottom - rect.Top;
        if (width <= 0 || height <= 0) throw new InvalidOperationException("Window has no visible area");
        using (Bitmap bmp = new Bitmap(width, height, PixelFormat.Format32bppArgb))
        {
            bool captured = false;
            using (Graphics g = Graphics.FromImage(bmp))
            {
                IntPtr hdc = g.GetHdc();
                try
                {
                    captured = PrintWindow(hwnd, hdc, 2); // PW_RENDERFULLCONTENT
                    if (!captured) captured = PrintWindow(hwnd, hdc, 0);
                }
                finally
                {
                    g.ReleaseHdc(hdc);
                }
                if (!captured)
                {
                    IntPtr srcDc = GetWindowDC(hwnd);
                    if (srcDc != IntPtr.Zero)
                    {
                        try
                        {
                            IntPtr dstDc = g.GetHdc();
                            try
                            {
                                captured = BitBlt(dstDc, 0, 0, width, height, srcDc, 0, 0, 0x00CC0020 | 0x40000000);
                            }
                            finally
                            {
                                g.ReleaseHdc(dstDc);
                            }
                        }
                        finally
                        {
                            ReleaseDC(hwnd, srcDc);
                        }
                    }
                }
            }
            if (!captured) throw new InvalidOperationException("PrintWindow and BitBlt both failed");
            WindowCaptureData data = new WindowCaptureData();
            data.hwnd = hwnd.ToInt64();
            data.title = GetTitle(hwnd);
            data.width = width;
            data.height = height;
            using (MemoryStream ms = new MemoryStream())
            {
                bmp.Save(ms, ImageFormat.Png);
                data.pngBase64 = Convert.ToBase64String(ms.ToArray());
            }
            return data;
        }
    }

    public static string AccessVbomMessage(string version)
    {
        return "\u672a\u542f\u7528 VBA \u5de5\u7a0b\u5bf9\u8c61\u6a21\u578b\u8bbf\u95ee\u6743\u9650\uff08AccessVBOM=0\uff09\uff0c\u65e0\u6cd5\u8bbf\u95ee VBE\u3002\u8bf7\u5728 Excel \u4e2d\u6253\u5f00\uff1a\u6587\u4ef6 \u2192 \u9009\u9879 \u2192 \u4fe1\u4efb\u4e2d\u5fc3 \u2192 \u4fe1\u4efb\u4e2d\u5fc3\u8bbe\u7f6e \u2192 \u5b8f\u8bbe\u7f6e\uff0c\u52fe\u9009\u201c\u4fe1\u4efb\u5bf9 VBA \u5de5\u7a0b\u5bf9\u8c61\u6a21\u578b\u7684\u8bbf\u95ee\u201d\uff1b\u6216\u8bbe\u7f6e\u6ce8\u518c\u8868 HKCU\\Software\\Microsoft\\Office\\" + version + ".0\\Excel\\Security\\AccessVBOM=1 \u540e\u91cd\u542f Excel\u3002 / Access to the VBA project object model is disabled (AccessVBOM=0). Enable \"Trust access to the VBA project object model\" in Excel Trust Center (File > Options > Trust Center > Trust Center Settings > Macro Settings), or set HKCU\\Software\\Microsoft\\Office\\" + version + ".0\\Excel\\Security\\AccessVBOM to 1 and restart Excel.";
    }

    public static string NoExcelMessage()
    {
        return "No running Excel instance was found and launchIfMissing is false. / \u672a\u627e\u5230\u6b63\u5728\u8fd0\u884c\u7684 Excel\u3002";
    }
}
'@

try {
    if (-not ('VbeNative' -as [type])) {
        $refs = @(
            [System.Uri].Assembly.Location,
            [System.Linq.Enumerable].Assembly.Location,
            [System.Drawing.Bitmap].Assembly.Location,
            [System.Windows.Forms.Form].Assembly.Location,
            [Microsoft.VisualBasic.Information].Assembly.Location
        ) | Where-Object { $_ } | Select-Object -Unique
        Add-Type -TypeDefinition $bridgeSource -Language CSharp -ReferencedAssemblies $refs
    }
} catch {
    [Console]::Error.WriteLine('VBE bridge helper compile failed: ' + $_.Exception.Message)
    if ($_.Exception.InnerException) { [Console]::Error.WriteLine($_.Exception.InnerException.Message) }
    exit 1
}

$script:Excel = $null
$script:OwnedExcel = $false
$script:LastSnapshot = $null

function Write-JsonLine {
    param($Payload)
    $json = ($Payload | ConvertTo-Json -Depth 16 -Compress)
    [Console]::Out.WriteLine($json)
    [Console]::Out.Flush()
}

function Get-Param {
    param($Params, [string]$Name, $Default = $null)
    if ($null -eq $Params) { return $Default }
    $prop = $Params.PSObject.Properties[$Name]
    if ($null -eq $prop -or $null -eq $prop.Value) { return $Default }
    return $prop.Value
}

function Get-InnerException {
    param([System.Exception]$Exception)
    $cur = $Exception
    $guard = 0
    while ($null -ne $cur -and $null -ne $cur.InnerException -and $guard -lt 16) {
        $tn = $cur.GetType().Name
        if ($cur -is [System.Reflection.TargetInvocationException] -or $cur -is [System.AggregateException] -or $tn -eq 'MethodInvocationException' -or $tn -eq 'RuntimeException') {
            $cur = $cur.InnerException
            $guard++
        } else {
            break
        }
    }
    return $cur
}

function Get-ErrorMessage {
    param([System.Exception]$Exception)
    $inner = Get-InnerException $Exception
    if ($null -eq $inner) { return '' }
    $msg = [string]$inner.Message
    if (-not $msg) { $msg = [string]$Exception.Message }
    return $msg
}

function Get-Excel {
    if ($null -eq $script:Excel) {
        throw 'Not connected to Excel. Call connect first.'
    }
    return $script:Excel
}

function Convert-VbeTypeToKind {
    param([int]$VbeType)
    if ($VbeType -eq 2) { return 'class' }
    if ($VbeType -eq 3) { return 'form' }
    if ($VbeType -eq 100) { return 'document' }
    return 'standard'
}

function Round-Pt {
    param($Value)
    return [Math]::Round([double]$Value, 2)
}

function Format-Num {
    param($Value)
    return ([double]$Value).ToString('0.##', [Globalization.CultureInfo]::InvariantCulture)
}

function Convert-OleColor {
    param($Value)
    try {
        $l = [int64]$Value
        if ($l -lt 0) { $l = $l + 4294967296 }
        return $l
    } catch {
        return $null
    }
}

function Convert-ToSignedInt32 {
    param($Value)
    $l = [int64]$Value
    if ($l -gt 2147483647) { $l = $l - 4294967296 }
    return [int]$l
}

function ConvertTo-Hashtable {
    param($Object)
    $h = @{}
    if ($null -eq $Object) { return $h }
    if ($Object -is [System.Collections.IDictionary]) {
        foreach ($k in $Object.Keys) { $h[[string]$k] = $Object[$k] }
        return $h
    }
    if ($Object -is [string] -or $Object -is [ValueType]) { return $h }
    foreach ($p in $Object.PSObject.Properties) { $h[[string]$p.Name] = $p.Value }
    return $h
}

function Get-ComSafe {
    param($Target, [string]$Name, $Default = $null)
    try {
        $v = [VbeNative]::Get($Target, $Name)
        if ($null -eq $v) { return $Default }
        return $v
    } catch {
        return $Default
    }
}

function Try-ComValue {
    param($Target, [string]$Name)
    try {
        return @{ ok = $true; value = [VbeNative]::Get($Target, $Name) }
    } catch {
        return @{ ok = $false; value = $null }
    }
}

# ---------------------------------------------------------------------------
# VBA project / component access
# ---------------------------------------------------------------------------

function Test-SameComObject {
    param($A, $B)
    if ($null -eq $A -or $null -eq $B) { return $false }
    try {
        $ua = [Runtime.InteropServices.Marshal]::GetIUnknownForObject($A)
        $ub = [Runtime.InteropServices.Marshal]::GetIUnknownForObject($B)
        try {
            return $ua.ToInt64() -eq $ub.ToInt64()
        } finally {
            try { $null = [Runtime.InteropServices.Marshal]::Release($ua) } catch {}
            try { $null = [Runtime.InteropServices.Marshal]::Release($ub) } catch {}
        }
    } catch {
        return $false
    }
}

function Get-WorkbookInfoForProject {
    param($Excel, $Project, [string]$ProjectName = '')
    $result = @{
        workbook = $null
        workbookName = ''
        workbookFullName = ''
    }
    $books = $null
    try { $books = [VbeNative]::Get($Excel, 'Workbooks') } catch { return $result }
    if ($null -eq $books) { return $result }
    $count = 0
    try { $count = [int][VbeNative]::Get($books, 'Count') } catch { $count = 0 }
    if ($count -le 0) { return $result }
    $projectFileName = ''
    try { $projectFileName = [string][VbeNative]::Get($Project, 'FileName') } catch {}
    $nameMatches = New-Object System.Collections.ArrayList
    for ($i = 1; $i -le $count; $i++) {
        $wb = $null
        try { $wb = [VbeNative]::GetWithArgs($books, 'Item', $i) } catch { continue }
        $wbp = $null
        try { $wbp = [VbeNative]::Get($wb, 'VBProject') } catch { $wbp = $null }
        $same = $false
        if ($null -ne $wbp) { $same = Test-SameComObject $wbp $Project }
        $wbFull = ''
        try { $wbFull = [string][VbeNative]::Get($wb, 'FullName') } catch {}
        if (-not $same -and $projectFileName -and $wbFull) {
            if ($wbFull -ieq $projectFileName) { $same = $true }
        }
        if ($same) {
            $wbName = ''
            try { $wbName = [string][VbeNative]::Get($wb, 'Name') } catch {}
            $result.workbook = $wb
            $result.workbookName = $wbName
            $result.workbookFullName = $wbFull
            return $result
        }
        if ($ProjectName -and $null -ne $wbp) {
            $wbpName = ''
            try { $wbpName = [string][VbeNative]::Get($wbp, 'Name') } catch {}
            if ($wbpName -ieq $ProjectName) {
                $wbName = ''
                try { $wbName = [string][VbeNative]::Get($wb, 'Name') } catch {}
                $null = $nameMatches.Add(@{
                    workbook = $wb
                    workbookName = $wbName
                    workbookFullName = $wbFull
                })
            }
        }
    }
    if ($nameMatches.Count -eq 1) {
        $only = $nameMatches[0]
        $result.workbook = $only['workbook']
        $result.workbookName = [string]$only['workbookName']
        $result.workbookFullName = [string]$only['workbookFullName']
    }
    return $result
}

function Find-VbProject {
    param([string]$Name)
    $excel = Get-Excel
    $vbe = [VbeNative]::Get($excel, 'VBE')
    if ([string]::IsNullOrEmpty($Name)) {
        $active = $null
        try { $active = [VbeNative]::Get($vbe, 'ActiveVBProject') } catch { $active = $null }
        if ($null -ne $active) { return $active }
        $projects = [VbeNative]::Get($vbe, 'VBProjects')
        $count = [int][VbeNative]::Get($projects, 'Count')
        if ($count -gt 0) { return [VbeNative]::GetWithArgs($projects, 'Item', 1) }
        throw 'No VBA project is available.'
    }
    $needle = $Name.Trim()
    if (-not $needle) { throw 'VBA project name is empty.' }
    $projects = [VbeNative]::Get($vbe, 'VBProjects')
    $count = [int][VbeNative]::Get($projects, 'Count')
    $entries = New-Object System.Collections.ArrayList
    for ($i = 1; $i -le $count; $i++) {
        $p = $null
        try { $p = [VbeNative]::GetWithArgs($projects, 'Item', $i) } catch { continue }
        $pname = ''
        try { $pname = [string][VbeNative]::Get($p, 'Name') } catch { continue }
        $fileName = ''
        try { $fileName = [string][VbeNative]::Get($p, 'FileName') } catch { $fileName = '' }
        $wbInfo = Get-WorkbookInfoForProject $excel $p $pname
        $wbName = [string]$wbInfo['workbookName']
        $wbFull = [string]$wbInfo['workbookFullName']
        $fileBase = ''
        if ($fileName) {
            try { $fileBase = [IO.Path]::GetFileName($fileName) } catch { $fileBase = $fileName }
        }
        if ((-not $fileBase) -and $wbFull) {
            try { $fileBase = [IO.Path]::GetFileName($wbFull) } catch { $fileBase = $wbFull }
        }
        $labelName = $wbName
        if (-not $labelName) { $labelName = $fileBase }
        $display = $pname
        if ($labelName) { $display = $pname + ' (' + $labelName + ')' }
        $null = $entries.Add(@{
            project = $p
            name = $pname
            fileName = $fileName
            workbookName = $wbName
            workbookFullName = $wbFull
            fileBase = $fileBase
            display = $display
        })
    }
    $exact = New-Object System.Collections.ArrayList
    foreach ($e in $entries) {
        $matched = $false
        $fileName = [string]$e['fileName']
        $wbFull = [string]$e['workbookFullName']
        $display = [string]$e['display']
        $wbName = [string]$e['workbookName']
        $fileBase = [string]$e['fileBase']
        if ($fileName -and ($needle -ieq $fileName)) { $matched = $true }
        if ($wbFull -and ($needle -ieq $wbFull)) { $matched = $true }
        if ($display -and ($needle -ieq $display)) { $matched = $true }
        if ($wbName -and ($needle -ieq $wbName)) { $matched = $true }
        if ($fileBase -and ($needle -ieq $fileBase)) { $matched = $true }
        if ($matched) { $null = $exact.Add($e) }
    }
    if ($exact.Count -eq 1) { return $exact[0]['project'] }
    if ($exact.Count -gt 1) {
        $labels = @($exact | ForEach-Object { [string]($_.display) }) -join '; '
        throw ("Ambiguous VBA project selector '" + $Name + "'. Matches multiple open projects: " + $labels)
    }
    $byName = New-Object System.Collections.ArrayList
    foreach ($e in $entries) {
        if ([string]$e['name'] -ieq $needle) { $null = $byName.Add($e) }
    }
    if ($byName.Count -eq 1) { return $byName[0]['project'] }
    if ($byName.Count -gt 1) {
        $labels = @($byName | ForEach-Object { [string]($_.display) }) -join '; '
        throw ("Ambiguous VBA project name '" + $Name + "': " + [string]$byName.Count + " open projects share this name. Specify the project FileName, full workbook path, or 'Name (WorkbookFileName)'. Candidates: " + $labels)
    }
    throw ('VBA project not found: ' + $Name)
}

function Find-VbComponent {
    param($Project, [string]$Name)
    if ([string]::IsNullOrEmpty($Name)) { throw 'component name is required' }
    $components = [VbeNative]::Get($Project, 'VBComponents')
    $count = [int][VbeNative]::Get($components, 'Count')
    for ($i = 1; $i -le $count; $i++) {
        $c = $null
        try { $c = [VbeNative]::GetWithArgs($components, 'Item', $i) } catch { continue }
        $n = ''
        try { $n = [string][VbeNative]::Get($c, 'Name') } catch { continue }
        if ($n -ieq $Name) { return $c }
    }
    throw ('VBA component not found: ' + $Name)
}

function Get-ProjectName {
    param($Project)
    try { return [string][VbeNative]::Get($Project, 'Name') } catch { return '' }
}

function Get-WorkbookNameForProject {
    param($Excel, $Project)
    $pname = Get-ProjectName $Project
    $info = Get-WorkbookInfoForProject $Excel $Project $pname
    return [string]$info['workbookName']
}

function Get-QualifiedMacroName {
    param($Excel, $Project, [string]$Component, [string]$Procedure)
    $wb = Get-WorkbookNameForProject $Excel $Project
    $target = $Procedure
    if ($Component) { $target = $Component + '.' + $Procedure }
    if ($wb) { return "'" + $wb.Replace("'", "''") + "'!" + $target }
    return $target
}

# ---------------------------------------------------------------------------
# Component info / code
# ---------------------------------------------------------------------------

function Get-ComponentCodeText {
    param($Component)
    $cm = [VbeNative]::Get($Component, 'CodeModule')
    $count = [int][VbeNative]::Get($cm, 'CountOfLines')
    if ($count -le 0) { return '' }
    return [string][VbeNative]::GetWithArgs($cm, 'Lines', 1, $count)
}

function Get-DesignerControlInfo {
    param($Control)
    $typeName = 'Unknown'
    try { $typeName = [VbeNative]::ComTypeName($Control) } catch {}
    $name = [VbeNative]::ToText((Get-ComSafe $Control 'Name' ''))
    $info = [ordered]@{
        name = $name
        type = $typeName
        leftPt = Round-Pt (Get-ComSafe $Control 'Left' 0)
        topPt = Round-Pt (Get-ComSafe $Control 'Top' 0)
        widthPt = Round-Pt (Get-ComSafe $Control 'Width' 0)
        heightPt = Round-Pt (Get-ComSafe $Control 'Height' 0)
        visible = [bool](Get-ComSafe $Control 'Visible' $true)
        enabled = [bool](Get-ComSafe $Control 'Enabled' $true)
        tabIndex = [int](Get-ComSafe $Control 'TabIndex' 0)
    }
    $progId = [VbeNative]::ProgIdForControlType($typeName)
    if ($progId) { $info['progId'] = $progId }
    $caption = Try-ComValue $Control 'Caption'
    if ($caption.ok) { $info['caption'] = [VbeNative]::ToText($caption.value) }
    $text = Try-ComValue $Control 'Text'
    if ($text.ok) { $info['text'] = [VbeNative]::ToText($text.value) }
    $value = Try-ComValue $Control 'Value'
    if ($value.ok) { $info['value'] = [VbeNative]::ToText($value.value) }
    $back = Try-ComValue $Control 'BackColor'
    if ($back.ok) { $col = Convert-OleColor $back.value; if ($null -ne $col) { $info['backColor'] = $col } }
    $fore = Try-ComValue $Control 'ForeColor'
    if ($fore.ok) { $col = Convert-OleColor $fore.value; if ($null -ne $col) { $info['foreColor'] = $col } }
    $font = Try-ComValue $Control 'Font'
    if ($font.ok -and $null -ne $font.value) {
        $fn = Try-ComValue $font.value 'Name'
        if ($fn.ok) { $info['fontName'] = [VbeNative]::ToText($fn.value) }
        $fs = Try-ComValue $font.value 'Size'
        if ($fs.ok) { $info['fontSize'] = Round-Pt $fs.value }
        $fb = Try-ComValue $font.value 'Bold'
        if ($fb.ok) { $info['fontBold'] = [bool]$fb.value }
        $fi = Try-ComValue $font.value 'Italic'
        if ($fi.ok) { $info['fontItalic'] = [bool]$fi.value }
    }
    return $info
}

function Add-ControlToCanonical {
    param($Builder, $Control)
    $keys = @('name', 'type', 'progId', 'leftPt', 'topPt', 'widthPt', 'heightPt', 'visible', 'enabled', 'tabIndex', 'caption', 'text', 'value', 'backColor', 'foreColor', 'fontName', 'fontSize', 'fontBold', 'fontItalic')
    foreach ($key in $keys) {
        if ($Control.Contains($key)) {
            $v = $Control[$key]
            if ($v -is [double] -or $v -is [single] -or $v -is [decimal]) { $v = Format-Num $v }
            elseif ($v -is [bool]) { if ($v) { $v = '1' } else { $v = '0' } }
            $null = $Builder.Append('|' + $key + '=' + [string]$v)
        }
    }
    $null = $Builder.Append("`n")
}

function Build-DesignerSnapshot {
    param([string]$ProjectName, [string]$ComponentName, $Component)
    $designer = [VbeNative]::Get($Component, 'Designer')
    $caption = ''
    $width = 0.0
    $height = 0.0
    $cap = Try-ComValue $designer 'Caption'
    if ($cap.ok) { $caption = [VbeNative]::ToText($cap.value) }
    $w = Try-ComValue $designer 'Width'
    if ($w.ok) { $width = Round-Pt $w.value }
    $h = Try-ComValue $designer 'Height'
    if ($h.ok) { $height = Round-Pt $h.value }
    $snapshot = [ordered]@{
        project = $ProjectName
        component = $ComponentName
        caption = $caption
        widthPt = $width
        heightPt = $height
    }
    $sb = New-Object System.Text.StringBuilder
    $null = $sb.Append('form|caption=' + $caption + '|w=' + (Format-Num $width) + '|h=' + (Format-Num $height))
    $back = Try-ComValue $designer 'BackColor'
    if ($back.ok) {
        $col = Convert-OleColor $back.value
        if ($null -ne $col) { $snapshot['backColor'] = $col; $null = $sb.Append('|bc=' + [string]$col) }
    }
    $fore = Try-ComValue $designer 'ForeColor'
    if ($fore.ok) {
        $col = Convert-OleColor $fore.value
        if ($null -ne $col) { $snapshot['foreColor'] = $col; $null = $sb.Append('|fc=' + [string]$col) }
    }
    $null = $sb.Append("`n")
    $controls = New-Object System.Collections.ArrayList
    $ctrlColl = $null
    try { $ctrlColl = [VbeNative]::Get($designer, 'Controls') } catch { $ctrlColl = $null }
    if ($null -ne $ctrlColl) {
        $count = 0
        try { $count = [int][VbeNative]::Get($ctrlColl, 'Count') } catch { $count = 0 }
        for ($i = 0; $i -lt $count; $i++) {
            $ctrl = $null
            try { $ctrl = [VbeNative]::GetWithArgs($ctrlColl, 'Item', $i) } catch { continue }
            $ci = Get-DesignerControlInfo $ctrl
            $null = $controls.Add($ci)
            Add-ControlToCanonical $sb $ci
        }
    }
    $snapshot['designerHash'] = [VbeNative]::Hash16($sb.ToString())
    $snapshot['controls'] = @($controls)
    return $snapshot
}

function Get-DesignerHashOnly {
    param($Component)
    try {
        $snap = Build-DesignerSnapshot '' '' $Component
        return [string]$snap['designerHash']
    } catch {
        return $null
    }
}

function Get-ComponentInfo {
    param($Project, $Component, [switch]$WithProcedures)
    $name = [string][VbeNative]::Get($Component, 'Name')
    $vbeType = [int][VbeNative]::Get($Component, 'Type')
    $kind = Convert-VbeTypeToKind $vbeType
    $info = [ordered]@{
        name = $name
        kind = $kind
        vbeType = $vbeType
        lineCount = 0
    }
    $code = ''
    $cm = $null
    try { $cm = [VbeNative]::Get($Component, 'CodeModule') } catch { $cm = $null }
    if ($null -ne $cm) {
        try { $info['lineCount'] = [int][VbeNative]::Get($cm, 'CountOfLines') } catch {}
        try {
            if ($info['lineCount'] -gt 0) {
                $code = [string][VbeNative]::GetWithArgs($cm, 'Lines', 1, $info['lineCount'])
            }
        } catch {}
        $info['codeHash'] = [VbeNative]::Hash16($code)
        if ($WithProcedures) {
            $procs = New-Object System.Collections.ArrayList
            try {
                $raw = [VbeNative]::GetProcedures($cm, $code)
                foreach ($p in @($raw)) {
                    $null = $procs.Add([ordered]@{
                        name = [string]$p.name
                        kind = [string]$p.kind
                        startLine = [int]$p.startLine
                        lineCount = [int]$p.lineCount
                    })
                }
            } catch {}
            $info['procedures'] = @($procs)
        }
    }
    if ($kind -eq 'document') {
        $props = $null
        try { $props = [VbeNative]::Get($Component, 'Properties') } catch { $props = $null }
        if ($null -ne $props) {
            try {
                $nameProp = [VbeNative]::GetWithArgs($props, 'Item', 'Name')
                $sheetName = [string][VbeNative]::Get($nameProp, 'Value')
                if ($sheetName) { $info['sheetName'] = $sheetName }
            } catch {}
            try {
                $visProp = [VbeNative]::GetWithArgs($props, 'Item', 'Visible')
                $sv = [int][VbeNative]::Get($visProp, 'Value')
                $info['sheetVisible'] = $sv
            } catch {}
        }
    }
    if ($kind -eq 'form' -or $kind -eq 'document') {
        $dh = Get-DesignerHashOnly $Component
        if ($dh) { $info['designerHash'] = $dh }
    }
    return $info
}

function Get-AllProjectInfos {
    $excel = Get-Excel
    $vbe = [VbeNative]::Get($excel, 'VBE')
    $projects = [VbeNative]::Get($vbe, 'VBProjects')
    $count = [int][VbeNative]::Get($projects, 'Count')
    $list = New-Object System.Collections.ArrayList
    for ($i = 1; $i -le $count; $i++) {
        $p = $null
        try { $p = [VbeNative]::GetWithArgs($projects, 'Item', $i) } catch { continue }
        $pname = ''
        try { $pname = [string][VbeNative]::Get($p, 'Name') } catch { $pname = 'Project' + $i }
        $fileName = ''
        try { $fileName = [string][VbeNative]::Get($p, 'FileName') } catch {}
        $protection = 0
        try { $protection = [int][VbeNative]::Get($p, 'Protection') } catch {}
        $components = New-Object System.Collections.ArrayList
        $comps = $null
        try { $comps = [VbeNative]::Get($p, 'VBComponents') } catch { $comps = $null }
        if ($null -ne $comps) {
            $cc = 0
            try { $cc = [int][VbeNative]::Get($comps, 'Count') } catch { $cc = 0 }
            for ($j = 1; $j -le $cc; $j++) {
                $c = $null
                try { $c = [VbeNative]::GetWithArgs($comps, 'Item', $j) } catch { continue }
                try { $null = $components.Add((Get-ComponentInfo -Project $p -Component $c -WithProcedures)) } catch {}
            }
        }
        $references = New-Object System.Collections.ArrayList
        $refs = $null
        try { $refs = [VbeNative]::Get($p, 'References') } catch { $refs = $null }
        if ($null -ne $refs) {
            $rc = 0
            try { $rc = [int][VbeNative]::Get($refs, 'Count') } catch { $rc = 0 }
            for ($r = 1; $r -le $rc; $r++) {
                $ref = $null
                try { $ref = [VbeNative]::GetWithArgs($refs, 'Item', $r) } catch { continue }
                $ri = [ordered]@{
                    name = ''
                    description = ''
                    guid = ''
                    major = 0
                    minor = 0
                    fullPath = ''
                    isBroken = $false
                    builtIn = $false
                }
                try { $ri['name'] = [string][VbeNative]::Get($ref, 'Name') } catch {}
                try { $ri['description'] = [string][VbeNative]::Get($ref, 'Description') } catch {}
                try { $ri['guid'] = [string][VbeNative]::Get($ref, 'GUID') } catch {}
                try { $ri['major'] = [int][VbeNative]::Get($ref, 'Major') } catch {}
                try { $ri['minor'] = [int][VbeNative]::Get($ref, 'Minor') } catch {}
                try { $ri['fullPath'] = [string][VbeNative]::Get($ref, 'FullPath') } catch {}
                try { $ri['isBroken'] = [bool][VbeNative]::Get($ref, 'IsBroken') } catch {}
                try { $ri['builtIn'] = [bool][VbeNative]::Get($ref, 'BuiltIn') } catch {}
                $null = $references.Add($ri)
            }
        }
        $null = $list.Add([ordered]@{
            name = $pname
            fileName = $fileName
            protection = $protection
            components = @($components)
            references = @($references)
        })
    }
    return @($list)
}

# ---------------------------------------------------------------------------
# Snapshot diffing for pollChanges
# ---------------------------------------------------------------------------

function Convert-ProjectsToSnapshot {
    param($Projects)
    $snap = @{}
    foreach ($p in @($Projects)) {
        if ($null -eq $p) { continue }
        $pname = [string]$p['name']
        $pk = $pname.ToLowerInvariant()
        $comps = @{}
        foreach ($c in @($p['components'])) {
            if ($null -eq $c) { continue }
            $cn = [string]$c['name']
            $dh = ''
            if ($c.Contains('designerHash') -and $null -ne $c['designerHash']) { $dh = [string]$c['designerHash'] }
            $comps[$cn.ToLowerInvariant()] = @{
                name = $cn
                kind = [string]$c['kind']
                vbeType = [int]$c['vbeType']
                codeHash = [string]$c['codeHash']
                designerHash = $dh
            }
        }
        $refLines = @()
        foreach ($r in @($p['references'])) {
            if ($null -eq $r) { continue }
            $refLines += ([string]$r['name'] + '|' + [string]$r['guid'] + '|' + [string]$r['major'] + '.' + [string]$r['minor'] + '|' + [string]$r['fullPath'] + '|' + [string]$r['isBroken'])
        }
        $refHash = [VbeNative]::Hash16(($refLines -join "`n"))
        $snap[$pk] = @{
            name = $pname
            fileName = [string]$p['fileName']
            protection = [int]$p['protection']
            refHash = $refHash
            components = $comps
        }
    }
    return $snap
}

function Update-SnapshotCodeHash {
    param($Project, $Component, [string]$Hash)
    if ($null -eq $script:LastSnapshot) { return }
    try {
        $pk = (Get-ProjectName $Project).ToLowerInvariant()
        $cn = ([string][VbeNative]::Get($Component, 'Name')).ToLowerInvariant()
        if ($script:LastSnapshot.ContainsKey($pk)) {
            $entry = $script:LastSnapshot[$pk]
            if ($entry['components'].ContainsKey($cn)) { $entry['components'][$cn]['codeHash'] = $Hash }
        }
    } catch {}
}

function Update-SnapshotDesignerHash {
    param($Project, [string]$ProjectName, [string]$ComponentName, [string]$Hash)
    if ($null -eq $script:LastSnapshot) { return }
    try {
        $pk = $ProjectName.ToLowerInvariant()
        $cn = $ComponentName.ToLowerInvariant()
        if ($script:LastSnapshot.ContainsKey($pk)) {
            $entry = $script:LastSnapshot[$pk]
            if ($entry['components'].ContainsKey($cn)) { $entry['components'][$cn]['designerHash'] = $Hash }
        }
    } catch {}
}

function Update-SnapshotAddComponent {
    param($Project, $Component, $Info)
    if ($null -eq $script:LastSnapshot) { return }
    try {
        $pk = (Get-ProjectName $Project).ToLowerInvariant()
        $cn = ([string]$Info['name']).ToLowerInvariant()
        if ($script:LastSnapshot.ContainsKey($pk)) {
            $dh = ''
            if ($Info.Contains('designerHash') -and $null -ne $Info['designerHash']) { $dh = [string]$Info['designerHash'] }
            $script:LastSnapshot[$pk]['components'][$cn] = @{
                name = [string]$Info['name']
                kind = [string]$Info['kind']
                vbeType = [int]$Info['vbeType']
                codeHash = [string]$Info['codeHash']
                designerHash = $dh
            }
        }
    } catch {}
}

function Update-SnapshotRemoveComponent {
    param([string]$ProjectName, [string]$ComponentName)
    if ($null -eq $script:LastSnapshot) { return }
    try {
        $pk = $ProjectName.ToLowerInvariant()
        $cn = $ComponentName.ToLowerInvariant()
        if ($script:LastSnapshot.ContainsKey($pk)) {
            if ($script:LastSnapshot[$pk]['components'].ContainsKey($cn)) {
                $script:LastSnapshot[$pk]['components'].Remove($cn)
            }
        }
    } catch {}
}

function Update-SnapshotRenameComponent {
    param([string]$ProjectName, [string]$OldName, [string]$NewName)
    if ($null -eq $script:LastSnapshot) { return }
    try {
        $pk = $ProjectName.ToLowerInvariant()
        $ok = $OldName.ToLowerInvariant()
        $nk = $NewName.ToLowerInvariant()
        if ($script:LastSnapshot.ContainsKey($pk) -and $script:LastSnapshot[$pk]['components'].ContainsKey($ok)) {
            $entry = $script:LastSnapshot[$pk]['components'][$ok]
            $entry['name'] = $NewName
            $script:LastSnapshot[$pk]['components'].Remove($ok)
            $script:LastSnapshot[$pk]['components'][$nk] = $entry
        }
    } catch {}
}

# ---------------------------------------------------------------------------
# Command: connect / disconnect
# ---------------------------------------------------------------------------

function Test-AccessVbomEnabled {
    param([string]$Major)
    $paths = @(
        ('HKCU:\Software\Microsoft\Office\' + $Major + '.0\Excel\Security'),
        ('HKCU:\Software\WOW6432Node\Microsoft\Office\' + $Major + '.0\Excel\Security')
    )
    foreach ($p in $paths) {
        try {
            $item = Get-ItemProperty -Path $p -Name AccessVBOM -ErrorAction Stop
            if ([int]$item.AccessVBOM -eq 1) { return $true }
        } catch {}
    }
    return $false
}

function Invoke-Disconnect {
    $excel = $script:Excel
    $owned = $script:OwnedExcel
    $script:Excel = $null
    $script:LastSnapshot = $null
    $script:OwnedExcel = $false
    if ($null -ne $excel) {
        if ($owned) {
            $prevAlerts = $null
            try {
                $prevAlerts = [VbeNative]::Get($excel, 'DisplayAlerts')
                $null = [VbeNative]::Set($excel, 'DisplayAlerts', $false)
            } catch { $prevAlerts = $null }
            try {
                $books = $null
                try { $books = [VbeNative]::Get($excel, 'Workbooks') } catch { $books = $null }
                if ($null -ne $books) {
                    $count = 0
                    try { $count = [int][VbeNative]::Get($books, 'Count') } catch { $count = 0 }
                    for ($i = $count; $i -ge 1; $i--) {
                        $wb = $null
                        try { $wb = [VbeNative]::GetWithArgs($books, 'Item', $i) } catch { continue }
                        $saved = $true
                        try { $saved = [bool][VbeNative]::Get($wb, 'Saved') } catch { $saved = $true }
                        if ($saved) {
                            try { $null = [VbeNative]::Call($wb, 'Close', $false) } catch {}
                        }
                    }
                }
            } catch {}
            try { $null = [VbeNative]::Call($excel, 'Quit') } catch {}
            if ($null -ne $prevAlerts) {
                try { $null = [VbeNative]::Set($excel, 'DisplayAlerts', $prevAlerts) } catch {}
            }
        }
        try { [Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) | Out-Null } catch {}
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [GC]::Collect()
    return [ordered]@{ disconnected = $true }
}

function Invoke-Connect {
    param($Params)
    $workbookPath = [string](Get-Param $Params 'workbookPath' '')
    $launchIfMissing = [bool](Get-Param $Params 'launchIfMissing' $true)
    if ($null -ne $script:Excel) {
        try { $null = Invoke-Disconnect } catch {}
    }
    $excel = $null
    $owned = $false
    $active = $null
    try { $active = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application') } catch { $active = $null }
    if ($null -ne $active) {
        $excel = $active
    } else {
        if (-not $launchIfMissing) { throw ([VbeNative]::NoExcelMessage()) }
        $excel = New-Object -ComObject Excel.Application
        $owned = $true
    }
    try {
        $version = [string][VbeNative]::Get($excel, 'Version')
        $major = '16'
        $vparts = $version.Split('.')
        if ($vparts.Length -gt 0 -and $vparts[0]) { $major = [string]$vparts[0] }
        if (-not (Test-AccessVbomEnabled $major)) {
            throw ([VbeNative]::AccessVbomMessage($major))
        }
        $vbe = $null
        try { $vbe = [VbeNative]::Get($excel, 'VBE') } catch { throw ([VbeNative]::AccessVbomMessage($major)) }
        $openedName = ''
        if ($workbookPath) {
            $full = $workbookPath
            try { $full = [IO.Path]::GetFullPath($workbookPath) } catch {}
            $workbooks = [VbeNative]::Get($excel, 'Workbooks')
            $wb = $null
            $count = 0
            try { $count = [int][VbeNative]::Get($workbooks, 'Count') } catch { $count = 0 }
            for ($i = 1; $i -le $count; $i++) {
                $w = $null
                try { $w = [VbeNative]::GetWithArgs($workbooks, 'Item', $i) } catch { continue }
                $wf = ''
                try { $wf = [string][VbeNative]::Get($w, 'FullName') } catch {}
                if ($wf) {
                    try {
                        if ([IO.Path]::GetFullPath($wf) -ieq $full) { $wb = $w; break }
                    } catch {
                        if ($wf -ieq $full) { $wb = $w; break }
                    }
                }
            }
            if ($null -eq $wb) {
                if (-not (Test-Path -LiteralPath $workbookPath)) {
                    throw ('Workbook not found: ' + $workbookPath)
                }
                $prevAlerts = $null
                try {
                    $prevAlerts = [VbeNative]::Get($excel, 'DisplayAlerts')
                    $null = [VbeNative]::Set($excel, 'DisplayAlerts', $false)
                } catch {}
                try {
                    $wb = [VbeNative]::GetWithArgs($workbooks, 'Open', $workbookPath)
                } finally {
                    if ($null -ne $prevAlerts) {
                        try { $null = [VbeNative]::Set($excel, 'DisplayAlerts', $prevAlerts) } catch {}
                    }
                }
            }
            if ($null -ne $wb) {
                try { $openedName = [string][VbeNative]::Get($wb, 'Name') } catch {}
            }
        }
        $script:Excel = $excel
        $script:OwnedExcel = $owned
        $projects = @(Get-AllProjectInfos)
        $script:LastSnapshot = Convert-ProjectsToSnapshot $projects
        $pidValue = 0
        try {
            $hwnd = [int64][VbeNative]::Get($excel, 'Hwnd')
            $pidValue = [VbeNative]::ProcessIdFromHwnd([IntPtr]$hwnd)
        } catch { $pidValue = 0 }
        $result = [ordered]@{
            connected = $true
            hostApp = 'Excel'
            hostVersion = $version
            projects = @($projects)
            message = ''
        }
        if ($pidValue -gt 0) { $result['pid'] = $pidValue }
        if ($openedName) {
            $msg = 'Connected to ' + $openedName
            if ($script:OwnedExcel) { $msg = $msg + ' (launched Excel)' }
            $result['message'] = $msg
        }
        return $result
    } catch {
        if ($owned -and $null -ne $excel) {
            try { $null = [VbeNative]::Call($excel, 'Quit') } catch {}
        }
        try {
            if ($null -ne $excel) { [Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) | Out-Null }
        } catch {}
        $script:Excel = $null
        $script:LastSnapshot = $null
        $script:OwnedExcel = $false
        throw
    }
}

# ---------------------------------------------------------------------------
# Command: listProjects / getComponentCode / setComponentCode
# ---------------------------------------------------------------------------

function Invoke-ListProjects {
    return @(Get-AllProjectInfos)
}

function Resolve-ProjectAndComponent {
    param($Params)
    $projectName = [string](Get-Param $Params 'project' '')
    $componentName = [string](Get-Param $Params 'component' '')
    $project = Find-VbProject $projectName
    $component = Find-VbComponent $project $componentName
    return @{ project = $project; component = $component; projectName = (Get-ProjectName $project); componentName = [string][VbeNative]::Get($component, 'Name') }
}

function Invoke-GetComponentCode {
    param($Params)
    $target = Resolve-ProjectAndComponent $Params
    $comp = $target.component
    $vbeType = [int][VbeNative]::Get($comp, 'Type')
    $code = Get-ComponentCodeText $comp
    return [ordered]@{
        project = $target.projectName
        component = $target.componentName
        kind = (Convert-VbeTypeToKind $vbeType)
        vbeType = $vbeType
        code = $code
        codeHash = [VbeNative]::Hash16($code)
    }
}

function Set-ComponentCodeInternal {
    param($Component, [string]$Code)
    $body = [VbeNative]::StripHeaders($Code)
    $cm = [VbeNative]::Get($Component, 'CodeModule')
    $original = ''
    $count = [int][VbeNative]::Get($cm, 'CountOfLines')
    if ($count -gt 0) { $original = [string][VbeNative]::GetWithArgs($cm, 'Lines', 1, $count) }
    try {
        $curCount = [int][VbeNative]::Get($cm, 'CountOfLines')
        if ($curCount -gt 0) { $null = [VbeNative]::Call($cm, 'DeleteLines', 1, $curCount) }
        if ($body.Length -gt 0) { $null = [VbeNative]::Call($cm, 'AddFromString', $body) }
        $stored = ''
        $newCount = [int][VbeNative]::Get($cm, 'CountOfLines')
        if ($newCount -gt 0) { $stored = [string][VbeNative]::GetWithArgs($cm, 'Lines', 1, $newCount) }
        if (-not [VbeNative]::IsEquivalentStoredCode($body, $stored)) {
            $storedHash = [VbeNative]::Hash16($stored)
            $expectedHash = [VbeNative]::Hash16($body)
            throw ('Component code read-back verification failed (expected ' + $expectedHash + ', got ' + $storedHash + ')')
        }
        return [VbeNative]::Hash16($stored)
    } catch {
        $writeError = $_
        try {
            $restoreCount = [int][VbeNative]::Get($cm, 'CountOfLines')
            if ($restoreCount -gt 0) { $null = [VbeNative]::Call($cm, 'DeleteLines', 1, $restoreCount) }
            if ($original.Length -gt 0) { $null = [VbeNative]::Call($cm, 'AddFromString', $original) }
        } catch {}
        throw $writeError
    }
}

function Invoke-SetComponentCode {
    param($Params)
    $target = Resolve-ProjectAndComponent $Params
    $code = [string](Get-Param $Params 'code' '')
    $hash = Set-ComponentCodeInternal $target.component $code
    Update-SnapshotCodeHash $target.project $target.component $hash
    return [ordered]@{ codeHash = $hash }
}

function Invoke-AddComponent {
    param($Params)
    $project = Find-VbProject ([string](Get-Param $Params 'project' ''))
    $kind = [string](Get-Param $Params 'kind' 'standard')
    $name = [string](Get-Param $Params 'name' '')
    $vbeType = 1
    switch ($kind.ToLowerInvariant()) {
        'class' { $vbeType = 2 }
        'form' { $vbeType = 3 }
        'document' { throw 'Cannot add a document component; document modules are created by the host application.' }
        default { $vbeType = 1 }
    }
    $comps = [VbeNative]::Get($project, 'VBComponents')
    $comp = [VbeNative]::Call($comps, 'Add', $vbeType)
    if ($name) { $null = [VbeNative]::Set($comp, 'Name', $name) }
    $info = Get-ComponentInfo -Project $project -Component $comp -WithProcedures
    Update-SnapshotAddComponent $project $comp $info
    return $info
}

function Invoke-RemoveComponent {
    param($Params)
    $target = Resolve-ProjectAndComponent $Params
    $project = $target.project
    $comp = $target.component
    $comps = [VbeNative]::Get($project, 'VBComponents')
    $null = [VbeNative]::Call($comps, 'Remove', $comp)
    Update-SnapshotRemoveComponent $target.projectName $target.componentName
    return [ordered]@{ removed = $true; project = $target.projectName; component = $target.componentName }
}

function Invoke-RenameComponent {
    param($Params)
    $projectName = [string](Get-Param $Params 'project' '')
    $oldName = [string](Get-Param $Params 'oldName' '')
    $newName = [string](Get-Param $Params 'newName' '')
    if (-not $newName) { throw 'newName is required' }
    $project = Find-VbProject $projectName
    $pname = Get-ProjectName $project
    $comp = Find-VbComponent $project $oldName
    $actualOld = [string][VbeNative]::Get($comp, 'Name')
    $null = [VbeNative]::Set($comp, 'Name', $newName)
    $actualNew = [string][VbeNative]::Get($comp, 'Name')
    Update-SnapshotRenameComponent $pname $actualOld $actualNew
    return [ordered]@{ project = $pname; oldName = $actualOld; newName = $actualNew }
}

# ---------------------------------------------------------------------------
# Command: runMacro / evalImmediate
# ---------------------------------------------------------------------------

function Invoke-RunMacro {
    param($Params)
    $excel = Get-Excel
    $project = Find-VbProject ([string](Get-Param $Params 'project' ''))
    $component = [string](Get-Param $Params 'component' '')
    $procedure = [string](Get-Param $Params 'procedure' '')
    if (-not $procedure) { throw 'procedure is required' }
    $rawArgs = Get-Param $Params 'args' $null
    $argList = New-Object System.Collections.ArrayList
    if ($null -ne $rawArgs) {
        foreach ($a in @($rawArgs)) { $null = $argList.Add($a) }
    }
    $macroName = Get-QualifiedMacroName $excel $project $component $procedure
    try {
        $value = [VbeNative]::RunMacro($excel, $macroName, $argList.ToArray())
        $ser = [VbeNative]::SerializeValue($value)
        return [ordered]@{ ok = $true; value = $ser.text; valueType = $ser.typeName }
    } catch {
        return [ordered]@{
            ok = $false
            errorNumber = [VbeNative]::VbaErrorNumber($_.Exception)
            errorDescription = [VbeNative]::VbaErrorDescription($_.Exception)
        }
    }
}

function New-TransientModule {
    param($Project)
    Remove-TransientModule $Project
    $comps = [VbeNative]::Get($Project, 'VBComponents')
    $modName = 'VBAdminxImm_' + ([guid]::NewGuid().ToString('N').Substring(0, 8))
    $module = $null
    try {
        $module = [VbeNative]::Call($comps, 'Add', 1)
        $null = [VbeNative]::Set($module, 'Name', $modName)
    } catch {
        if ($null -ne $module) {
            try { $null = [VbeNative]::Call($comps, 'Remove', $module) } catch {}
        }
        throw
    }
    return @{ module = $module; name = $modName }
}

function Remove-TransientModule {
    param($Project, [string]$Name = '')
    try {
        $comps = [VbeNative]::Get($Project, 'VBComponents')
        $count = [int][VbeNative]::Get($comps, 'Count')
        for ($i = $count; $i -ge 1; $i--) {
            $c = $null
            try { $c = [VbeNative]::GetWithArgs($comps, 'Item', $i) } catch { continue }
            $n = ''
            try { $n = [string][VbeNative]::Get($c, 'Name') } catch { continue }
            if (-not $n) { continue }
            $owned = $false
            if ($Name -and ($n -ieq $Name)) { $owned = $true }
            elseif ($n -ilike 'VBAdminxImm_*') { $owned = $true }
            if (-not $owned) { continue }
            try { $null = [VbeNative]::Call($comps, 'Remove', $c) } catch {}
        }
    } catch {}
}

function New-EvalModuleCode {
    param([string]$Expression)
    $lines = @(
        'Public Function VBAdminxEval() As Variant',
        ('    VBAdminxEval = ' + $Expression),
        'End Function',
        '',
        'Public Function VBAdminxEvalPack() As String',
        '    Dim vbaR As Variant',
        '    Dim vbaT As String',
        '    Dim vbaO As String',
        '    On Error Resume Next',
        '    vbaR = VBAdminxEval()',
        '    If Err.Number <> 0 Then',
        '        VBAdminxEvalPack = "E" & Chr(30) & CStr(Err.Number) & Chr(30) & Err.Description',
        '        Err.Clear',
        '        Exit Function',
        '    End If',
        '    On Error GoTo 0',
        '    vbaT = TypeName(vbaR)',
        '    If IsEmpty(vbaR) Then',
        '        vbaO = ""',
        '    ElseIf IsNull(vbaR) Then',
        '        vbaO = "Null"',
        '    ElseIf IsArray(vbaR) Then',
        '        vbaO = VBAdminxArrayText(vbaR)',
        '    ElseIf IsObject(vbaR) Then',
        '        If TypeName(vbaR) = "Range" Then',
        '            On Error Resume Next',
        '            If vbaR.CountLarge = 1 Then',
        '                vbaO = CStr(vbaR.Value)',
        '            Else',
        '                vbaO = CStr(vbaR.Address(False, False)) & " = " & VBAdminxArrayText(vbaR.Value)',
        '            End If',
        '            If Err.Number <> 0 Then',
        '                Err.Clear',
        '                vbaO = "<Range>"',
        '            End If',
        '            On Error GoTo 0',
        '        Else',
        '            On Error Resume Next',
        '            vbaO = CStr(vbaR)',
        '            If Err.Number <> 0 Then',
        '                Err.Clear',
        '                vbaO = "<" & vbaT & ">"',
        '            End If',
        '            On Error GoTo 0',
        '        End If',
        '    Else',
        '        On Error Resume Next',
        '        vbaO = CStr(vbaR)',
        '        If Err.Number <> 0 Then',
        '            Err.Clear',
        '            vbaO = "<" & vbaT & ">"',
        '        End If',
        '        On Error GoTo 0',
        '    End If',
        '    VBAdminxEvalPack = "V" & Chr(30) & vbaT & Chr(30) & vbaO',
        'End Function',
        '',
        'Private Function VBAdminxArrayText(ByVal vbaA As Variant) As String',
        '    Dim vbaI As Long',
        '    Dim vbaJ As Long',
        '    Dim vbaLb1 As Long',
        '    Dim vbaUb1 As Long',
        '    Dim vbaLb2 As Long',
        '    Dim vbaUb2 As Long',
        '    Dim vbaS As String',
        '    Dim vbaV As Variant',
        '    On Error Resume Next',
        '    If Not IsArray(vbaA) Then',
        '        VBAdminxArrayText = CStr(vbaA)',
        '        Exit Function',
        '    End If',
        '    vbaLb1 = LBound(vbaA, 1)',
        '    vbaUb1 = UBound(vbaA, 1)',
        '    vbaLb2 = 0',
        '    vbaUb2 = -1',
        '    vbaJ = LBound(vbaA, 2)',
        '    If Err.Number = 0 Then',
        '        vbaLb2 = vbaJ',
        '        vbaUb2 = UBound(vbaA, 2)',
        '        If Err.Number <> 0 Then',
        '            Err.Clear',
        '            vbaLb2 = 0',
        '            vbaUb2 = -1',
        '        End If',
        '    Else',
        '        Err.Clear',
        '    End If',
        '    For vbaI = vbaLb1 To vbaUb1',
        '        If vbaUb2 >= vbaLb2 Then',
        '            For vbaJ = vbaLb2 To vbaUb2',
        '                If Len(vbaS) > 0 Then vbaS = vbaS & ", "',
        '                vbaV = vbaA(vbaI, vbaJ)',
        '                If IsObject(vbaV) Then',
        '                    vbaS = vbaS & "<" & TypeName(vbaV) & ">"',
        '                ElseIf IsNull(vbaV) Then',
        '                    vbaS = vbaS & "Null"',
        '                Else',
        '                    vbaS = vbaS & CStr(vbaV)',
        '                End If',
        '            Next vbaJ',
        '        Else',
        '            If Len(vbaS) > 0 Then vbaS = vbaS & ", "',
        '            vbaV = vbaA(vbaI)',
        '            If IsObject(vbaV) Then',
        '                vbaS = vbaS & "<" & TypeName(vbaV) & ">"',
        '            ElseIf IsNull(vbaV) Then',
        '                vbaS = vbaS & "Null"',
        '            Else',
        '                vbaS = vbaS & CStr(vbaV)',
        '            End If',
        '        End If',
        '    Next vbaI',
        '    VBAdminxArrayText = "[" & vbaS & "]"',
        'End Function'
    )
    return ($lines -join "`r`n")
}

function New-StatementModuleCode {
    param([string]$Statement)
    $lines = New-Object System.Collections.ArrayList
    $null = $lines.Add('Public Sub VBAdminxExec()')
    foreach ($ln in ($Statement -split "`r?`n")) {
        $null = $lines.Add('    ' + $ln)
    }
    $null = $lines.Add('End Sub')
    return ($lines -join "`r`n")
}

function Invoke-EvaluateFallback {
    param($Excel, [string]$Expression)
    $e = $Expression.Trim()
    if (-not $e) {
        return [ordered]@{ ok = $false; output = ''; errorNumber = 0; errorDescription = 'expression is empty' }
    }
    try {
        $val = [VbeNative]::Call($Excel, 'Evaluate', $e)
        $ser = [VbeNative]::SerializeValue($val)
        return [ordered]@{ ok = $true; output = $ser.text; valueType = $ser.typeName }
    } catch {
        return [ordered]@{
            ok = $false
            output = ''
            errorNumber = [VbeNative]::VbaErrorNumber($_.Exception)
            errorDescription = [VbeNative]::VbaErrorDescription($_.Exception)
        }
    }
}

function Invoke-EvalImmediate {
    param($Params)
    $excel = Get-Excel
    $project = Find-VbProject ([string](Get-Param $Params 'project' ''))
    $inputText = [string](Get-Param $Params 'expression' '')
    $trimmed = $inputText.Trim()
    if (-not $trimmed) {
        return [ordered]@{ ok = $false; output = ''; errorNumber = 0; errorDescription = 'expression is empty' }
    }
    $protection = 0
    try { $protection = [int][VbeNative]::Get($project, 'Protection') } catch { $protection = 0 }
    $isExplicitExpr = $trimmed.StartsWith('?')
    $exprOnly = $trimmed
    if ($isExplicitExpr) { $exprOnly = $trimmed.Substring(1).Trim() }
    if ($protection -ne 0) {
        if ($isExplicitExpr) { return Invoke-EvaluateFallback $excel $exprOnly }
        return Invoke-EvaluateFallback $excel $trimmed
    }
    $looksStatement = $false
    if (-not $isExplicitExpr) {
        if ($trimmed.Contains("`n") -or $trimmed -match '(?im)^\s*(?:Set\s+|Call\s+|Dim\s+|ReDim\s+|Const\s+|If\s+|For\s+|Do\b|While\s+|Until\s+|Select\s+Case\b|With\s+|On\s+Error\b|Exit\s+|MsgBox\b|Debug\.|Range\(|ActiveCell|ActiveSheet|ActiveWorkbook|ThisWorkbook|Worksheets\(|Sheets\(|Cells\(|Rows\(|Columns\(|Application\.|Workbooks\(|CommandBars|SendKeys|Kill\b|Shell\b|ChDir\b|MkDir\b|FileCopy\b|Open\s+.+\s+For\b)' -or $trimmed -match '^\s*[A-Za-z_][A-Za-z0-9_\.]*\s*=\s*[^=]') {
            $looksStatement = $true
        }
    }
    $modes = @()
    if ($isExplicitExpr) { $modes = @('expr') }
    elseif ($looksStatement) { $modes = @('stmt', 'expr') }
    else { $modes = @('expr', 'stmt') }
    $created = $false
    $lastErrNum = 0
    $lastErrDesc = ''
    try {
        $wbName = Get-WorkbookNameForProject $excel $project
        $module = $null
        $modName = '__VBAdminxImmediate'
        try {
            $createdInfo = New-TransientModule $project
            $module = $createdInfo.module
            $modName = [string]$createdInfo.name
            $created = $true
        } catch {
            if ($isExplicitExpr) { return Invoke-EvaluateFallback $excel $exprOnly }
            return Invoke-EvaluateFallback $excel $trimmed
        }
        $qualBase = $modName
        if ($wbName) { $qualBase = "'" + $wbName.Replace("'", "''") + "'!" + $modName }
        $cm = [VbeNative]::Get($module, 'CodeModule')
        $noArgs = New-Object 'System.Object[]' 0
        foreach ($mode in $modes) {
            try {
                $cnt = [int][VbeNative]::Get($cm, 'CountOfLines')
                if ($cnt -gt 0) { $null = [VbeNative]::Call($cm, 'DeleteLines', 1, $cnt) }
                if ($mode -eq 'expr') { $code = New-EvalModuleCode $exprOnly }
                else { $code = New-StatementModuleCode $trimmed }
                $null = [VbeNative]::Call($cm, 'AddFromString', $code)
            } catch {
                $lastErrNum = [VbeNative]::VbaErrorNumber($_.Exception)
                $lastErrDesc = [VbeNative]::VbaErrorDescription($_.Exception)
                continue
            }
            try {
                if ($mode -eq 'expr') {
                    $packVal = [VbeNative]::RunMacro($excel, ($qualBase + '.VBAdminxEvalPack'), $noArgs)
                    $pack = [string]$packVal
                    $parts = $pack.Split([char[]]@(30))
                    if ($parts.Length -ge 1 -and $parts[0] -eq 'V') {
                        $vt = ''
                        if ($parts.Length -ge 2) { $vt = [string]$parts[1] }
                        $out = ''
                        if ($parts.Length -ge 3) {
                            $out = [string]::Join([string][char]30, $parts, 2, $parts.Length - 2)
                        }
                        return [ordered]@{ ok = $true; output = $out; valueType = $vt }
                    } elseif ($parts.Length -ge 1 -and $parts[0] -eq 'E') {
                        $en = 0
                        if ($parts.Length -ge 2) { try { $en = [int]$parts[1] } catch { $en = 0 } }
                        $ed = ''
                        if ($parts.Length -ge 3) { $ed = [string]$parts[2] }
                        return [ordered]@{ ok = $false; output = ''; errorNumber = $en; errorDescription = $ed }
                    } else {
                        return [ordered]@{ ok = $true; output = $pack; valueType = 'String' }
                    }
                } else {
                    $null = [VbeNative]::RunMacro($excel, ($qualBase + '.VBAdminxExec'), $noArgs)
                    return [ordered]@{ ok = $true; output = 'OK'; valueType = 'Empty' }
                }
            } catch {
                $lastErrNum = [VbeNative]::VbaErrorNumber($_.Exception)
                $lastErrDesc = [VbeNative]::VbaErrorDescription($_.Exception)
                continue
            }
        }
        return [ordered]@{ ok = $false; output = ''; errorNumber = $lastErrNum; errorDescription = $lastErrDesc }
    } finally {
        if ($created) { Remove-TransientModule $project $modName }
    }
}

# ---------------------------------------------------------------------------
# Command: form designer
# ---------------------------------------------------------------------------

function Invoke-GetFormDesigner {
    param($Params)
    $target = Resolve-ProjectAndComponent $Params
    return (Build-DesignerSnapshot $target.projectName $target.componentName $target.component)
}

function Find-DesignerControl {
    param($Controls, [string]$Name)
    $count = [int][VbeNative]::Get($Controls, 'Count')
    for ($i = 0; $i -lt $count; $i++) {
        $c = $null
        try { $c = [VbeNative]::GetWithArgs($Controls, 'Item', $i) } catch { continue }
        $n = [VbeNative]::ToText((Get-ComSafe $c 'Name' ''))
        if ($n -ieq $Name) { return $c }
    }
    throw ('Form control not found: ' + $Name)
}

function Set-ControlProperties {
    param($Target, $Properties)
    $props = ConvertTo-Hashtable $Properties
    foreach ($key in $props.Keys) {
        $value = $props[$key]
        switch ([string]$key) {
            'leftPt' { $null = [VbeNative]::Set($Target, 'Left', [double]$value) }
            'topPt' { $null = [VbeNative]::Set($Target, 'Top', [double]$value) }
            'widthPt' { $null = [VbeNative]::Set($Target, 'Width', [double]$value) }
            'heightPt' { $null = [VbeNative]::Set($Target, 'Height', [double]$value) }
            'left' { $null = [VbeNative]::Set($Target, 'Left', [double]$value) }
            'top' { $null = [VbeNative]::Set($Target, 'Top', [double]$value) }
            'width' { $null = [VbeNative]::Set($Target, 'Width', [double]$value) }
            'height' { $null = [VbeNative]::Set($Target, 'Height', [double]$value) }
            'caption' { $null = [VbeNative]::Set($Target, 'Caption', [string]$value) }
            'text' { $null = [VbeNative]::Set($Target, 'Text', [string]$value) }
            'value' { $null = [VbeNative]::Set($Target, 'Value', $value) }
            'visible' { $null = [VbeNative]::Set($Target, 'Visible', [bool]$value) }
            'enabled' { $null = [VbeNative]::Set($Target, 'Enabled', [bool]$value) }
            'tabIndex' { $null = [VbeNative]::Set($Target, 'TabIndex', [int]$value) }
            'backColor' { $null = [VbeNative]::Set($Target, 'BackColor', (Convert-ToSignedInt32 $value)) }
            'foreColor' { $null = [VbeNative]::Set($Target, 'ForeColor', (Convert-ToSignedInt32 $value)) }
            'fontName' {
                $font = [VbeNative]::Get($Target, 'Font')
                $null = [VbeNative]::Set($font, 'Name', [string]$value)
            }
            'fontSize' {
                $font = [VbeNative]::Get($Target, 'Font')
                $null = [VbeNative]::Set($font, 'Size', [double]$value)
            }
            'fontBold' {
                $font = [VbeNative]::Get($Target, 'Font')
                $null = [VbeNative]::Set($font, 'Bold', [bool]$value)
            }
            'fontItalic' {
                $font = [VbeNative]::Get($Target, 'Font')
                $null = [VbeNative]::Set($font, 'Italic', [bool]$value)
            }
            'progId' { }
            'name' {
                $null = [VbeNative]::Set($Target, 'Name', [string]$value)
            }
            default {
                $null = [VbeNative]::Set($Target, [string]$key, $value)
            }
        }
    }
}

function Invoke-SetFormControl {
    param($Params)
    $target = Resolve-ProjectAndComponent $Params
    $controlName = [string](Get-Param $Params 'controlName' '')
    $properties = Get-Param $Params 'properties' $null
    $designer = [VbeNative]::Get($target.component, 'Designer')
    if ($controlName -ieq '__FORM__') {
        Set-ControlProperties $designer $properties
    } else {
        if (-not $controlName) { throw 'controlName is required' }
        $controls = [VbeNative]::Get($designer, 'Controls')
        $ctrl = Find-DesignerControl $controls $controlName
        Set-ControlProperties $ctrl $properties
    }
    $snap = Build-DesignerSnapshot $target.projectName $target.componentName $target.component
    Update-SnapshotDesignerHash $target.project $target.projectName $target.componentName ([string]$snap['designerHash'])
    return $snap
}

function Invoke-AddFormControl {
    param($Params)
    $target = Resolve-ProjectAndComponent $Params
    $controlType = [string](Get-Param $Params 'controlType' '')
    $name = [string](Get-Param $Params 'name' '')
    $bounds = ConvertTo-Hashtable (Get-Param $Params 'boundsPt' $null)
    if (-not $controlType) { throw 'controlType is required' }
    if (-not $name) { throw 'name is required' }
    $designer = [VbeNative]::Get($target.component, 'Designer')
    $controls = [VbeNative]::Get($designer, 'Controls')
    $progId = [VbeNative]::ProgIdForControlType($controlType)
    $newCtrl = [VbeNative]::Call($controls, 'Add', $progId, $name, $true)
    $props = @{}
    if ($bounds.ContainsKey('left')) { $props['leftPt'] = $bounds['left'] }
    if ($bounds.ContainsKey('top')) { $props['topPt'] = $bounds['top'] }
    if ($bounds.ContainsKey('width')) { $props['widthPt'] = $bounds['width'] }
    if ($bounds.ContainsKey('height')) { $props['heightPt'] = $bounds['height'] }
    if ($props.Count -gt 0) { Set-ControlProperties $newCtrl $props }
    $snap = Build-DesignerSnapshot $target.projectName $target.componentName $target.component
    Update-SnapshotDesignerHash $target.project $target.projectName $target.componentName ([string]$snap['designerHash'])
    return $snap
}

function Invoke-RemoveFormControl {
    param($Params)
    $target = Resolve-ProjectAndComponent $Params
    $controlName = [string](Get-Param $Params 'controlName' '')
    if (-not $controlName) { throw 'controlName is required' }
    $designer = [VbeNative]::Get($target.component, 'Designer')
    $controls = [VbeNative]::Get($designer, 'Controls')
    $ctrl = Find-DesignerControl $controls $controlName
    $removed = $false
    try {
        $null = [VbeNative]::Call($controls, 'Remove', $ctrl)
        $removed = $true
    } catch { $removed = $false }
    if (-not $removed) {
        try {
            $null = [VbeNative]::Call($controls, 'Remove', $controlName)
            $removed = $true
        } catch { $removed = $false }
    }
    if (-not $removed) {
        $null = [VbeNative]::Set($ctrl, 'Visible', $false)
        try { $null = [VbeNative]::Call($ctrl, 'Cut') } catch {}
    }
    $snap = Build-DesignerSnapshot $target.projectName $target.componentName $target.component
    Update-SnapshotDesignerHash $target.project $target.projectName $target.componentName ([string]$snap['designerHash'])
    return $snap
}

# ---------------------------------------------------------------------------
# Command: window capture / focus / dock
# ---------------------------------------------------------------------------

function Get-ExcelProcessId {
    param($Excel)
    try {
        $hwnd = [int64][VbeNative]::Get($Excel, 'Hwnd')
        return [VbeNative]::ProcessIdFromHwnd([IntPtr]$hwnd)
    } catch {
        return 0
    }
}

function Get-VbeMainWindowObject {
    param($Excel)
    $vbe = [VbeNative]::Get($Excel, 'VBE')
    return [VbeNative]::Get($vbe, 'MainWindow')
}

function Get-VbeWindowObject {
    param($Excel, [string]$Target, $Params)
    $t = $Target.ToLowerInvariant()
    if ($t -eq 'main') {
        try { $null = [VbeNative]::Set($Excel, 'Visible', $true) } catch {}
        $w = Get-VbeMainWindowObject $Excel
        $null = [VbeNative]::Set($w, 'Visible', $true)
        return $w
    }
    $projectName = [string](Get-Param $Params 'project' '')
    $componentName = [string](Get-Param $Params 'component' '')
    if (-not $componentName) { throw ('component is required for target: ' + $Target) }
    $project = Find-VbProject $projectName
    try { $null = [VbeNative]::Set($Excel, 'Visible', $true) } catch {}
    try {
        $mainWin = Get-VbeMainWindowObject $Excel
        $null = [VbeNative]::Set($mainWin, 'Visible', $true)
    } catch {}
    if ($t -eq 'designer') {
        $comp = Find-VbComponent $project $componentName
        $w = $null
        try { $w = [VbeNative]::Call($comp, 'DesignerWindow') } catch {
            try { $w = [VbeNative]::Get($comp, 'DesignerWindow') } catch {
                throw ('Cannot open designer window for component: ' + $componentName)
            }
        }
        try { $null = [VbeNative]::Set($w, 'Visible', $true) } catch {}
        try { $null = [VbeNative]::Call($w, 'SetFocus') } catch {}
        return $w
    }
    if ($t -eq 'code') {
        $comp = Find-VbComponent $project $componentName
        $cm = [VbeNative]::Get($comp, 'CodeModule')
        $pane = [VbeNative]::Get($cm, 'CodePane')
        $null = [VbeNative]::Call($pane, 'Show')
        $w = [VbeNative]::Get($pane, 'Window')
        try { $null = [VbeNative]::Set($w, 'Visible', $true) } catch {}
        return $w
    }
    throw ('Unknown window target: ' + $Target)
}

function Get-VbeWindowHwnd {
    param($Excel, $Window)
    $h = 0
    try { $h = [int64][VbeNative]::Get($Window, 'HWND') } catch { $h = 0 }
    if ($h -ne 0) { return [IntPtr]$h }
    $mainHwnd = [IntPtr]::Zero
    try {
        $mainWin = Get-VbeMainWindowObject $Excel
        $mh = [int64][VbeNative]::Get($mainWin, 'HWND')
        if ($mh -ne 0) { $mainHwnd = [IntPtr]$mh }
    } catch { $mainHwnd = [IntPtr]::Zero }
    $caption = ''
    try { $caption = [string][VbeNative]::Get($Window, 'Caption') } catch { $caption = '' }
    if ($caption) {
        $found = [VbeNative]::FindWindowByTitle($caption, (Get-ExcelProcessId $Excel))
        if ($found -ne 0) { return [IntPtr]$found }
        if ($mainHwnd -ne [IntPtr]::Zero) {
            $childFound = [VbeNative]::FindChildWindowByTitle($mainHwnd, $caption)
            if ($childFound -ne 0) { return [IntPtr]$childFound }
        }
    }
    if ($mainHwnd -ne [IntPtr]::Zero) { return $mainHwnd }
    throw 'Cannot resolve VBE window HWND'
}

function Invoke-CaptureVbeWindow {
    param($Params)
    $excel = Get-Excel
    $target = [string](Get-Param $Params 'target' 'main')
    $window = Get-VbeWindowObject $excel $target $Params
    $hwnd = Get-VbeWindowHwnd $excel $window
    [VbeNative]::EnsureVisible($hwnd)
    $cap = [VbeNative]::CaptureWindow($hwnd)
    return [ordered]@{
        target = $target
        hwnd = [int64]$cap.hwnd
        title = [string]$cap.title
        width = [int]$cap.width
        height = [int]$cap.height
        pngBase64 = [string]$cap.pngBase64
    }
}

function Invoke-FocusVbeWindow {
    param($Params)
    $excel = Get-Excel
    $target = [string](Get-Param $Params 'target' 'main')
    $window = Get-VbeWindowObject $excel $target $Params
    $hwnd = Get-VbeWindowHwnd $excel $window
    [VbeNative]::ShowAndFocus($hwnd)
    return [ordered]@{ focused = $true; target = $target }
}

function Invoke-DockVbeWindow {
    param($Params)
    $excel = Get-Excel
    $target = [string](Get-Param $Params 'target' 'main')
    $x = [int](Get-Param $Params 'x' 0)
    $y = [int](Get-Param $Params 'y' 0)
    $width = [int](Get-Param $Params 'width' 800)
    $height = [int](Get-Param $Params 'height' 600)
    $window = Get-VbeWindowObject $excel $target $Params
    $hwnd = Get-VbeWindowHwnd $excel $window
    [VbeNative]::DockWindow($hwnd, $x, $y, $width, $height)
    return [ordered]@{ docked = $true; target = $target }
}

# ---------------------------------------------------------------------------
# Command: pollChanges
# ---------------------------------------------------------------------------

function Invoke-PollChanges {
    $projects = @(Get-AllProjectInfos)
    $fresh = Convert-ProjectsToSnapshot $projects
    $changes = New-Object System.Collections.ArrayList
    if ($null -eq $script:LastSnapshot) {
        $script:LastSnapshot = $fresh
        return [ordered]@{ changes = @(); projects = @($projects) }
    }
    $excel = Get-Excel
    $vbe = [VbeNative]::Get($excel, 'VBE')
    $vbProjects = [VbeNative]::Get($vbe, 'VBProjects')

    foreach ($pk in @($fresh.Keys)) {
        $cur = $fresh[$pk]
        $prev = $script:LastSnapshot[$pk]
        if ($null -eq $prev) {
            $null = $changes.Add([ordered]@{ kind = 'projectStructureChanged'; project = [string]$cur['name'] })
            foreach ($ck in @($cur['components'].Keys)) {
                $comp = $cur['components'][$ck]
                $code = ''
                try {
                    $p = Find-VbProject ([string]$cur['name'])
                    $c = Find-VbComponent $p ([string]$comp['name'])
                    $code = Get-ComponentCodeText $c
                } catch {}
                $null = $changes.Add([ordered]@{
                    kind = 'componentAdded'
                    project = [string]$cur['name']
                    component = [string]$comp['name']
                    componentKind = [string]$comp['kind']
                    code = $code
                    codeHash = [string]$comp['codeHash']
                })
            }
            continue
        }
        if ([string]$prev['refHash'] -ne [string]$cur['refHash'] -or [int]$prev['protection'] -ne [int]$cur['protection'] -or [string]$prev['fileName'] -ne [string]$cur['fileName']) {
            $null = $changes.Add([ordered]@{ kind = 'projectStructureChanged'; project = [string]$cur['name'] })
        }
        foreach ($oldKey in @($prev['components'].Keys)) {
            if (-not $cur['components'].ContainsKey($oldKey)) {
                $old = $prev['components'][$oldKey]
                $null = $changes.Add([ordered]@{
                    kind = 'componentRemoved'
                    project = [string]$cur['name']
                    component = [string]$old['name']
                    componentKind = [string]$old['kind']
                })
            }
        }
        foreach ($ck in @($cur['components'].Keys)) {
            $comp = $cur['components'][$ck]
            if (-not $prev['components'].ContainsKey($ck)) {
                $code = ''
                try {
                    $p = Find-VbProject ([string]$cur['name'])
                    $c = Find-VbComponent $p ([string]$comp['name'])
                    $code = Get-ComponentCodeText $c
                } catch {}
                $null = $changes.Add([ordered]@{
                    kind = 'componentAdded'
                    project = [string]$cur['name']
                    component = [string]$comp['name']
                    componentKind = [string]$comp['kind']
                    code = $code
                    codeHash = [string]$comp['codeHash']
                })
                continue
            }
            $old = $prev['components'][$ck]
            if ([string]$old['codeHash'] -ne [string]$comp['codeHash']) {
                $code = ''
                try {
                    $p = Find-VbProject ([string]$cur['name'])
                    $c = Find-VbComponent $p ([string]$comp['name'])
                    $code = Get-ComponentCodeText $c
                } catch {}
                $null = $changes.Add([ordered]@{
                    kind = 'codeChanged'
                    project = [string]$cur['name']
                    component = [string]$comp['name']
                    componentKind = [string]$comp['kind']
                    code = $code
                    codeHash = [string]$comp['codeHash']
                })
            }
            $newDesigner = ''
            if ($comp.ContainsKey('designerHash')) { $newDesigner = [string]$comp['designerHash'] }
            $oldDesigner = ''
            if ($old.ContainsKey('designerHash')) { $oldDesigner = [string]$old['designerHash'] }
            if ($newDesigner -and $oldDesigner -ne $newDesigner) {
                $null = $changes.Add([ordered]@{
                    kind = 'designerChanged'
                    project = [string]$cur['name']
                    component = [string]$comp['name']
                    componentKind = [string]$comp['kind']
                    designerHash = $newDesigner
                })
            }
        }
    }
    foreach ($pk in @($script:LastSnapshot.Keys)) {
        if (-not $fresh.ContainsKey($pk)) {
            $prev = $script:LastSnapshot[$pk]
            $null = $changes.Add([ordered]@{ kind = 'projectStructureChanged'; project = [string]$prev['name'] })
        }
    }
    $script:LastSnapshot = $fresh
    return [ordered]@{ changes = @($changes); projects = @($projects) }
}

# ---------------------------------------------------------------------------
# Dispatch loop
# ---------------------------------------------------------------------------

function Invoke-BridgeCommand {
    param([string]$Command, $Params)
    switch ($Command) {
        'ping' {
            return [ordered]@{
                pong = $true
                pid = $PID
                psVersion = $PSVersionTable.PSVersion.ToString()
                platform = [string]$env:PROCESSOR_ARCHITECTURE
            }
        }
        'connect' { return Invoke-Connect $Params }
        'disconnect' { return Invoke-Disconnect }
        'listProjects' { return Invoke-ListProjects }
        'getComponentCode' { return Invoke-GetComponentCode $Params }
        'setComponentCode' { return Invoke-SetComponentCode $Params }
        'addComponent' { return Invoke-AddComponent $Params }
        'removeComponent' { return Invoke-RemoveComponent $Params }
        'renameComponent' { return Invoke-RenameComponent $Params }
        'runMacro' { return Invoke-RunMacro $Params }
        'evalImmediate' { return Invoke-EvalImmediate $Params }
        'getFormDesigner' { return Invoke-GetFormDesigner $Params }
        'setFormControl' { return Invoke-SetFormControl $Params }
        'addFormControl' { return Invoke-AddFormControl $Params }
        'removeFormControl' { return Invoke-RemoveFormControl $Params }
        'captureVbeWindow' { return Invoke-CaptureVbeWindow $Params }
        'focusVbeWindow' { return Invoke-FocusVbeWindow $Params }
        'dockVbeWindow' { return Invoke-DockVbeWindow $Params }
        'pollChanges' { return Invoke-PollChanges }
        default { throw ('Unknown bridge command: ' + $Command) }
    }
}

while ($true) {
    $line = [Console]::In.ReadLine()
    if ($null -eq $line) { break }
    if ($line.Trim().Length -eq 0) { continue }
    $requestId = $null
    try {
        $request = ConvertFrom-Json -InputObject $line
        $requestId = $request.id
        $command = [string]$request.command
        $params = $null
        if ($null -ne $request.PSObject.Properties['params']) { $params = $request.params }
        $result = Invoke-BridgeCommand $command $params
        Write-JsonLine ([ordered]@{ id = $requestId; ok = $true; result = $result })
    } catch {
        $ex = $_.Exception
        $msg = Get-ErrorMessage $ex
        if (-not $msg) { $msg = [string]$ex }
        $errType = $ex.GetType().Name
        try {
            $inner = Get-InnerException $ex
            if ($null -ne $inner) { $errType = $inner.GetType().Name; $innerMsg = [string]$inner.Message; if ($innerMsg) { $msg = $innerMsg } }
        } catch {}
        Write-JsonLine ([ordered]@{ id = $requestId; ok = $false; error = [ordered]@{ message = $msg; type = $errType } })
    }
}
