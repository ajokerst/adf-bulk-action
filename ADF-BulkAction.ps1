#requires -Version 5.1
<#
.SYNOPSIS
    ADF Bulk Action: bulk changes to an Azure Data Factory that is saved in an Azure DevOps Git repository.

.DESCRIPTION
    Pages
      Connect              sign in, choose the repository and branch, load the factory
      Edit a trigger       add or remove pipelines on one trigger, or delete it
      Create               build a trigger, or change the settings of an existing one
      Bulk clone           copy one trigger once per pipeline
      Start or stop        set runtimeState on every trigger that runs the chosen pipelines
      Data source          point datasets at another linked service
      Integration runtime  point linked services at another integration runtime
      Export               save JSON files to a folder
      Annotations          add, remove or replace annotations
      Concurrency          set pipeline concurrency and activity timeouts
      Orphans              delete triggers, datasets and linked services that nothing uses

    Every change is shown as a line by line diff first. Nothing is written until you press Commit.
    Commits go straight to the chosen branch (no pull request), and are refused if someone
    changed the same file in Git after you loaded it. Deletes are refused after any newer commit.

    Runs on Windows PowerShell 5.1 or PowerShell 7 on Windows. Needs the Az.Accounts module.
    The Azure DevOps repository must keep the factory folders (trigger, pipeline, ...) at its root.
    Logs     : .\logs\ADFBulkAction\<session>\session.log next to this script
    Settings : ADF_BulkAction.settings.json next to this script

.PARAMETER TenantId
    Optional Microsoft Entra tenant ID or domain to sign in to. Leave it out to use your default tenant.

.PARAMETER Organization
    Optional Azure DevOps organization to select after sign-in.

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\ADF-BulkAction.ps1

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\ADF-BulkAction.ps1 -TenantId contoso.onmicrosoft.com -Organization contoso
#>
[CmdletBinding()]
param(
    [string]$TenantId = '',
    [string]$Organization = ''
)

$ErrorActionPreference = 'Stop'
$ProgressPreference    = 'SilentlyContinue'

# WPF needs a single-threaded apartment. Start again in one if this host is not.
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
    if (-not $PSCommandPath) { throw 'Run this script from its file.' }
    $argList = @('-NoProfile', '-STA', '-ExecutionPolicy', 'Bypass', '-File', "`"$PSCommandPath`"")
    foreach ($k in $PSBoundParameters.Keys) {
        # Start-Process joins the arguments with spaces, so each value is quoted here.
        $v = ([string]$PSBoundParameters[$k]).Replace('"', '').TrimEnd('\')
        if ($v -and $k -in 'TenantId', 'Organization') { $argList += "-$k"; $argList += "`"$v`"" }
    }
    Start-Process -FilePath ((Get-Process -Id $PID).Path) -ArgumentList $argList
    return
}

# -----------------------------------------------------------------
# Fixed values
# -----------------------------------------------------------------
$script:TenantId    = $TenantId.Trim()                         # empty = your default tenant
$script:DefaultOrg  = $Organization.Trim()                     # empty = the last one used, or the only one
$script:AdoRoot     = 'https://dev.azure.com'
$script:VsspsRoot   = 'https://app.vssps.visualstudio.com'
$script:AdoResource = '499b84ac-1321-427f-aa17-267ca6975798'   # Microsoft's public resource ID for Azure DevOps, the same for everyone

# -----------------------------------------------------------------
# Folders, log
# -----------------------------------------------------------------
$script:Here         = $(if ($PSScriptRoot) { $PSScriptRoot } else { $env:TEMP })
$script:SettingsFile = Join-Path $script:Here 'ADF_BulkAction.settings.json'
$script:HistoryFile  = Join-Path $env:APPDATA 'AdfBulkAction_MassStartStop_History.json'
$script:CacheDir     = Join-Path $env:LOCALAPPDATA 'AdfBulkAction\cache'
$script:LogRoot      = Join-Path $script:Here 'logs\ADFBulkAction'
$script:LogDir       = Join-Path $script:LogRoot (Get-Date -Format 'yyyyMMdd_HHmmss')
try { $null = [IO.Directory]::CreateDirectory($script:LogDir) }
catch { $script:LogRoot = Join-Path $env:TEMP 'ADFBulkAction'; $script:LogDir = Join-Path $script:LogRoot (Get-Date -Format 'yyyyMMdd_HHmmss'); $null = [IO.Directory]::CreateDirectory($script:LogDir) }
$script:LogFile = Join-Path $script:LogDir 'session.log'
$script:LogRows = $null

function Protect-LogText {
    # Sign-in errors can carry tokens or claims challenges. They do not belong in a log.
    param([string]$Text)
    $Text -replace '(?i)Bearer\s+[\w.+/=-]{8,}', 'Bearer [removed]' -replace 'eyJ[\w+/=.-]{15,}', '[removed]' -replace '(?i)(claims(?:challenge)?["'']?\s*[=:\s]\s*["'']?)[\w+/=%.-]{20,}', '$1[removed]'
}

function Write-Log {
    param([string]$Message, [ValidateSet('INFO', 'SUCCESS', 'WARN', 'ERROR', 'DEBUG')][string]$Level = 'INFO')
    $Message = Protect-LogText $Message
    try { [IO.File]::AppendAllText($script:LogFile, "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss.fff')] [$Level] $Message`r`n") } catch { }
    if ($null -eq $script:LogRows) { return }
    $row = New-Object AdfTool.LogLine
    $row.Time = Get-Date -Format 'HH:mm:ss'; $row.Level = $Level; $row.Text = $Message
    $script:LogRows.Add($row)
    while ($script:LogRows.Count -gt 2000) { $script:LogRows.RemoveAt(0) }
    if ($ui.LogBox.Visibility -eq 'Visible') { $ui.LogList.ScrollIntoView($row) }
}

function Write-ErrorLog {
    param($ErrorRecord, [string]$Context)
    $e = $ErrorRecord.Exception
    Write-Log "$Context failed: $(Get-InnerMessage $e)" 'ERROR'
    $more = @("  type: $($e.GetType().FullName)", "  at  : line $($ErrorRecord.InvocationInfo.ScriptLineNumber)  $(([string]$ErrorRecord.InvocationInfo.Line).Trim())", "  stack: $($ErrorRecord.ScriptStackTrace)") -join "`r`n"
    try { [IO.File]::AppendAllText($script:LogFile, "$(Protect-LogText $more)`r`n") } catch { }
}

# -----------------------------------------------------------------
# Core types: JSON, diff, git ids, list models
# -----------------------------------------------------------------
$script:TypeSource = @'
using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Globalization;
using System.Management.Automation;
using System.Security.Cryptography;
using System.Text;

namespace AdfTool
{
    // JSON reader/writer that round-trips ADF Studio files byte for byte.
    // It replaces ConvertFrom-Json / ConvertTo-Json because those (in PowerShell 5.1)
    // choke on "__type", cut off deep nesting, and rewrite the whole file's layout.
    public static class Json
    {
        public static object Parse(string s)
        {
            if (s == null) throw new ArgumentNullException("s");
            Reader r = new Reader(s);
            return r.ReadDocument();
        }

        private sealed class Reader
        {
            private readonly string s; private int i;
            public Reader(string text) { s = text; i = 0; if (s.Length > 0 && s[0] == '\uFEFF') i = 1; }

            public object ReadDocument()
            {
                Ws();
                if (i >= s.Length) throw Err("The file is empty");
                object v = Value(0);
                Ws();
                if (i < s.Length) throw Err("Unexpected text after the end of the JSON");
                return v;
            }
            private FormatException Err(string m)
            {
                int line = 1; int end = Math.Min(i, s.Length);
                for (int k = 0; k < end; k++) if (s[k] == '\n') line++;
                return new FormatException(m + " (line " + line + ").");
            }
            private void Ws() { while (i < s.Length) { char c = s[i]; if (c == ' ' || c == '\t' || c == '\r' || c == '\n') i++; else break; } }

            private object Value(int depth)
            {
                if (depth > 500) throw Err("The JSON is nested too deeply");
                Ws();
                if (i >= s.Length) throw Err("The JSON ends too early");
                char c = s[i];
                if (c == '{') return Obj(depth);
                if (c == '[') return Arr(depth);
                if (c == '"') return Str();
                if (c == 't' && Lit("true")) return true;
                if (c == 'f' && Lit("false")) return false;
                if (c == 'n' && Lit("null")) return null;
                if (c == '-' || (c >= '0' && c <= '9')) return Num();
                throw Err("Unexpected character '" + c + "'");
            }
            private bool Lit(string w)
            {
                if (string.CompareOrdinal(s, i, w, 0, w.Length) == 0) { i += w.Length; return true; }
                return false;
            }
            private object Obj(int depth)
            {
                PSObject o = new PSObject();
                i++; Ws();
                if (i < s.Length && s[i] == '}') { i++; return o; }
                while (true)
                {
                    Ws();
                    if (i >= s.Length || s[i] != '"') throw Err("Expected a property name");
                    string name = Str();
                    if (name.Length == 0) throw Err("A property has an empty name");
                    Ws();
                    if (i >= s.Length || s[i] != ':') throw Err("Expected ':' after \"" + name + "\"");
                    i++;
                    object v = Value(depth + 1);
                    if (o.Properties[name] != null)
                        throw Err("Property \"" + name + "\" appears twice (or differs only by upper/lower case)");
                    o.Properties.Add(new PSNoteProperty(name, v));
                    Ws();
                    if (i >= s.Length) throw Err("The JSON ends too early");
                    if (s[i] == ',') { i++; continue; }
                    if (s[i] == '}') { i++; return o; }
                    throw Err("Expected ',' or '}'");
                }
            }
            private object Arr(int depth)
            {
                List<object> l = new List<object>();
                i++; Ws();
                if (i < s.Length && s[i] == ']') { i++; return l.ToArray(); }
                while (true)
                {
                    l.Add(Value(depth + 1));
                    Ws();
                    if (i >= s.Length) throw Err("The JSON ends too early");
                    if (s[i] == ',') { i++; continue; }
                    if (s[i] == ']') { i++; return l.ToArray(); }
                    throw Err("Expected ',' or ']'");
                }
            }
            private string Str()
            {
                i++;
                int start = i;
                while (i < s.Length && s[i] != '"' && s[i] != '\\') i++;
                if (i < s.Length && s[i] == '"') { string fast = s.Substring(start, i - start); i++; return fast; }
                StringBuilder b = new StringBuilder();
                b.Append(s, start, i - start);
                while (true)
                {
                    if (i >= s.Length) throw Err("A text value is not closed");
                    char c = s[i++];
                    if (c == '"') return b.ToString();
                    if (c != '\\') { b.Append(c); continue; }
                    if (i >= s.Length) throw Err("A text value is not closed");
                    char e = s[i++];
                    switch (e)
                    {
                        case '"': b.Append('"'); break;
                        case '\\': b.Append('\\'); break;
                        case '/': b.Append('/'); break;
                        case 'b': b.Append('\b'); break;
                        case 'f': b.Append('\f'); break;
                        case 'n': b.Append('\n'); break;
                        case 'r': b.Append('\r'); break;
                        case 't': b.Append('\t'); break;
                        case 'u':
                            int cp;
                            if (i + 4 > s.Length || !int.TryParse(s.Substring(i, 4), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out cp)) throw Err("Bad \\u escape");
                            b.Append((char)cp); i += 4; break;
                        default: throw Err("Bad escape '\\" + e + "'");
                    }
                }
            }
            private object Num()
            {
                int start = i;
                if (s[i] == '-') i++;
                bool plain = true;
                while (i < s.Length)
                {
                    char c = s[i];
                    if (c >= '0' && c <= '9') { i++; continue; }
                    if (c == '.' || c == 'e' || c == 'E' || c == '+' || c == '-') { plain = false; i++; continue; }
                    break;
                }
                string t = s.Substring(start, i - start);
                CultureInfo inv = CultureInfo.InvariantCulture;
                if (plain)
                {
                    int n; if (int.TryParse(t, NumberStyles.AllowLeadingSign, inv, out n)) return n;
                    long g; if (long.TryParse(t, NumberStyles.AllowLeadingSign, inv, out g)) return g;
                }
                decimal d;
                if (decimal.TryParse(t, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint, inv, out d) && d.ToString(inv) == t) return d;
                double f;
                if (double.TryParse(t, NumberStyles.Float, inv, out f)) return f;
                throw Err("Bad number '" + t + "'");
            }
        }

        // Reads "a.b.c" and returns null when any part is missing.
        public static object Get(object o, string path)
        {
            foreach (string part in path.Split('.'))
            {
                PSObject p = o as PSObject;
                if (p == null) return null;
                PSPropertyInfo q = p.Properties[part];
                if (q == null) return null;
                o = q.Value;
            }
            PSObject r = o as PSObject;
            return (r != null && !(r.BaseObject is PSCustomObject)) ? r.BaseObject : o;
        }
        public static string Text(object o, string path) { object v = Get(o, path); return v == null ? "" : Convert.ToString(v, CultureInfo.InvariantCulture); }
        // Changes a value without moving the property, so the diff stays small.
        public static void Set(object parent, string name, object value)
        {
            PSObject p = parent as PSObject;
            if (p == null) throw new InvalidOperationException("Cannot set \"" + name + "\": its parent is missing.");
            PSPropertyInfo q = p.Properties[name];
            if (q != null) q.Value = value; else p.Properties.Add(new PSNoteProperty(name, value));
        }
        public static void Remove(object parent, string name) { PSObject p = parent as PSObject; if (p != null && p.Properties[name] != null) p.Properties.Remove(name); }

        // Every reference in a resource, as "DatasetReference|name".
        public static HashSet<string> References(object o)
        {
            HashSet<string> r = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            Refs(o, r); return r;
        }
        private static void Refs(object o, HashSet<string> r)
        {
            PSObject p = o as PSObject;
            if (p != null && !(p.BaseObject is PSCustomObject)) { o = p.BaseObject; p = null; }
            if (p != null)
            {
                PSPropertyInfo n = p.Properties["referenceName"], t = p.Properties["type"];
                if (n != null && n.Value is string) r.Add((t != null && t.Value is string ? (string)t.Value : "Any") + "|" + (string)n.Value);
                foreach (PSPropertyInfo q in p.Properties) if (q.MemberType == PSMemberTypes.NoteProperty) Refs(q.Value, r);
                return;
            }
            if (o is string) return;
            IEnumerable a = o as IEnumerable;
            if (a != null) foreach (object x in a) Refs(x, r);
        }
        // Sets policy.timeout on every activity that has a policy, at any depth.
        public static int SetTimeouts(object o, string timeout)
        {
            PSObject p = o as PSObject; int c = 0;
            if (p != null && !(p.BaseObject is PSCustomObject)) { o = p.BaseObject; p = null; }
            if (p != null)
            {
                PSPropertyInfo pol = p.Properties["policy"];
                if (pol != null && p.Properties["type"] != null && p.Properties["name"] != null && pol.Value is PSObject) { Set(pol.Value, "timeout", timeout); c++; }
                List<object> kids = new List<object>();
                foreach (PSPropertyInfo q in p.Properties) if (q.MemberType == PSMemberTypes.NoteProperty) kids.Add(q.Value);
                foreach (object k in kids) c += SetTimeouts(k, timeout);
                return c;
            }
            if (o is string) return 0;
            IEnumerable a = o as IEnumerable;
            if (a != null) foreach (object x in a) c += SetTimeouts(x, timeout);
            return c;
        }

        // Layout of an existing file, so an edited file keeps it.
        public static string DetectIndent(string s)
        {
            if (string.IsNullOrEmpty(s)) return "\t";
            int nl = s.IndexOf('\n');
            while (nl >= 0 && nl + 1 < s.Length)
            {
                int k = nl + 1;
                while (k < s.Length && (s[k] == ' ' || s[k] == '\t')) k++;
                if (k < s.Length && s[k] == '"' && k > nl + 1)
                {
                    string ind = s.Substring(nl + 1, k - nl - 1);
                    return ind.Length > 8 ? "    " : ind;
                }
                nl = s.IndexOf('\n', nl + 1);
            }
            return "\t";
        }
        public static string DetectNewline(string s) { return (s != null && s.IndexOf("\r\n", StringComparison.Ordinal) >= 0) ? "\r\n" : "\n"; }

        // Writes v using the layout (indent, line ending, final newline) of 'like'.
        public static string WriteLike(object v, string like)
        {
            string nl = DetectNewline(like);
            string r = Write(v, DetectIndent(like), nl);
            if (!string.IsNullOrEmpty(like) && like.EndsWith("\n", StringComparison.Ordinal)) r += nl;
            return r;
        }
        public static string Write(object v, string indent, string newline)
        {
            StringBuilder b = new StringBuilder();
            W(b, v, indent, newline, 0);
            return b.ToString();
        }
        private static void Nl(StringBuilder b, string ind, string nl, int d) { b.Append(nl); for (int k = 0; k < d; k++) b.Append(ind); }
        private static void W(StringBuilder b, object v, string ind, string nl, int d)
        {
            if (d > 500) throw new InvalidOperationException("The JSON is nested too deeply.");
            PSObject p = v as PSObject;
            if (p != null && !(p.BaseObject is PSCustomObject)) { v = p.BaseObject; p = null; }
            if (v == null || v == System.Management.Automation.Internal.AutomationNull.Value) { b.Append("null"); return; }
            if (p != null)
            {
                bool any = false;
                foreach (PSPropertyInfo q in p.Properties)
                {
                    if (q.MemberType != PSMemberTypes.NoteProperty) continue;
                    b.Append(any ? "," : "{"); any = true;
                    Nl(b, ind, nl, d + 1); S(b, q.Name); b.Append(": "); W(b, q.Value, ind, nl, d + 1);
                }
                if (any) { Nl(b, ind, nl, d); b.Append('}'); } else b.Append("{}");
                return;
            }
            string s = v as string;
            if (s != null) { S(b, s); return; }
            if (v is bool) { b.Append((bool)v ? "true" : "false"); return; }
            if (v is char) { S(b, v.ToString()); return; }
            if (v is DateTime) { S(b, ((DateTime)v).ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture) + (((DateTime)v).Kind == DateTimeKind.Utc ? "Z" : "")); return; }
            if (v is double) { b.Append(((double)v).ToString("R", CultureInfo.InvariantCulture)); return; }
            if (v is float) { b.Append(((float)v).ToString("R", CultureInfo.InvariantCulture)); return; }
            IDictionary h = v as IDictionary;
            if (h != null)
            {
                bool any = false;
                foreach (DictionaryEntry e in h)
                {
                    b.Append(any ? "," : "{"); any = true;
                    Nl(b, ind, nl, d + 1); S(b, Convert.ToString(e.Key, CultureInfo.InvariantCulture)); b.Append(": "); W(b, e.Value, ind, nl, d + 1);
                }
                if (any) { Nl(b, ind, nl, d); b.Append('}'); } else b.Append("{}");
                return;
            }
            IEnumerable a = v as IEnumerable;
            if (a != null)
            {
                bool any = false;
                foreach (object o in a)
                {
                    b.Append(any ? "," : "["); any = true;
                    Nl(b, ind, nl, d + 1); W(b, o, ind, nl, d + 1);
                }
                if (any) { Nl(b, ind, nl, d); b.Append(']'); } else b.Append("[]");
                return;
            }
            if (v is sbyte || v is byte || v is short || v is ushort || v is int || v is uint || v is long || v is ulong || v is decimal)
            { b.Append(((IFormattable)v).ToString(null, CultureInfo.InvariantCulture)); return; }
            S(b, v.ToString());
        }
        private static void S(StringBuilder b, string s)
        {
            b.Append('"');
            foreach (char c in s)
            {
                switch (c)
                {
                    case '"': b.Append("\\\""); break;
                    case '\\': b.Append("\\\\"); break;
                    case '\b': b.Append("\\b"); break;
                    case '\f': b.Append("\\f"); break;
                    case '\n': b.Append("\\n"); break;
                    case '\r': b.Append("\\r"); break;
                    case '\t': b.Append("\\t"); break;
                    default:
                        if (c < ' ') b.Append("\\u").Append(((int)c).ToString("x4", CultureInfo.InvariantCulture));
                        else b.Append(c);
                        break;
                }
            }
            b.Append('"');
        }
    }

    public static class Git
    {
        // Same id git gives the file, so a cached copy can be proven identical.
        public static string BlobId(byte[] content)
        {
            byte[] head = Encoding.ASCII.GetBytes("blob " + content.Length.ToString(CultureInfo.InvariantCulture) + "\0");
            byte[] all = new byte[head.Length + content.Length];
            Buffer.BlockCopy(head, 0, all, 0, head.Length);
            Buffer.BlockCopy(content, 0, all, head.Length, content.Length);
            using (SHA1 sha = SHA1.Create())
            {
                StringBuilder b = new StringBuilder(40);
                foreach (byte x in sha.ComputeHash(all)) b.Append(x.ToString("x2", CultureInfo.InvariantCulture));
                return b.ToString();
            }
        }
    }

    public sealed class DiffLine
    {
        public string Kind { get; set; }   // Same, Add, Del, Skip
        public string OldNo { get; set; }
        public string NewNo { get; set; }
        public string Sign { get; set; }
        public string Text { get; set; }
    }
    public sealed class DiffResult
    {
        public List<DiffLine> Lines { get; set; }
        public int Added { get; set; }
        public int Removed { get; set; }
    }
    public static class Diff
    {
        private static string[] Split(string s)
        {
            if (string.IsNullOrEmpty(s)) return new string[0];
            string[] a = s.Replace("\r\n", "\n").Split('\n');
            if (a.Length > 0 && a[a.Length - 1].Length == 0) Array.Resize(ref a, a.Length - 1);
            return a;
        }
        public static DiffResult Compare(string oldText, string newText, int context)
        {
            string[] a = Split(oldText), b = Split(newText);
            int pre = 0;
            while (pre < a.Length && pre < b.Length && string.Equals(a[pre], b[pre], StringComparison.Ordinal)) pre++;
            int suf = 0;
            while (suf < a.Length - pre && suf < b.Length - pre && string.Equals(a[a.Length - 1 - suf], b[b.Length - 1 - suf], StringComparison.Ordinal)) suf++;
            List<DiffLine> all = new List<DiffLine>();
            for (int k = 0; k < pre; k++) all.Add(L("Same", k + 1, k + 1, a[k]));
            int n = a.Length - pre - suf, m = b.Length - pre - suf;
            if (n == 0 || m == 0 || !Myers(a, b, pre, n, m, all))
            {
                for (int k = 0; k < n; k++) all.Add(L("Del", pre + k + 1, 0, a[pre + k]));
                for (int k = 0; k < m; k++) all.Add(L("Add", 0, pre + k + 1, b[pre + k]));
            }
            for (int k = 0; k < suf; k++) all.Add(L("Same", a.Length - suf + k + 1, b.Length - suf + k + 1, a[a.Length - suf + k]));

            DiffResult r = new DiffResult();
            foreach (DiffLine q in all) { if (q.Kind == "Add") r.Added++; else if (q.Kind == "Del") r.Removed++; }
            r.Lines = context < 0 ? all : Fold(all, context);
            return r;
        }
        // Shortest edit script. Returns false when the texts are too different to be worth aligning.
        private static bool Myers(string[] a, string[] b, int pre, int n, int m, List<DiffLine> into)
        {
            int max = Math.Min(n + m, 4000), off = max + 1;
            int[] v = new int[2 * max + 3];
            List<int[]> trace = new List<int[]>();
            int found = -1;
            for (int d = 0; d <= max && found < 0; d++)
            {
                int[] snap = new int[2 * d + 3];
                Array.Copy(v, off - d - 1, snap, 0, snap.Length);
                trace.Add(snap);
                for (int k = -d; k <= d; k += 2)
                {
                    int x = (k == -d || (k != d && v[off + k - 1] < v[off + k + 1])) ? v[off + k + 1] : v[off + k - 1] + 1;
                    int y = x - k;
                    while (x < n && y < m && string.Equals(a[pre + x], b[pre + y], StringComparison.Ordinal)) { x++; y++; }
                    v[off + k] = x;
                    if (x >= n && y >= m) { found = d; break; }
                }
            }
            if (found < 0) return false;
            List<DiffLine> rev = new List<DiffLine>();
            int cx = n, cy = m;
            for (int d = found; d >= 0; d--)
            {
                int[] w = trace[d]; int o = d + 1; int k = cx - cy;
                int pk = (k == -d || (k != d && w[o + k - 1] < w[o + k + 1])) ? k + 1 : k - 1;
                int px = d == 0 ? 0 : w[o + pk], py = d == 0 ? 0 : px - pk;
                while (cx > px && cy > py) { rev.Add(L("Same", pre + cx, pre + cy, a[pre + cx - 1])); cx--; cy--; }
                if (d == 0) break;
                if (cx == px) { rev.Add(L("Add", 0, pre + cy, b[pre + cy - 1])); } else { rev.Add(L("Del", pre + cx, 0, a[pre + cx - 1])); }
                cx = px; cy = py;
            }
            rev.Reverse();
            // Show removals before additions inside one changed block.
            int p = 0;
            while (p < rev.Count)
            {
                if (rev[p].Kind == "Same") { into.Add(rev[p]); p++; continue; }
                int q = p; while (q < rev.Count && rev[q].Kind != "Same") q++;
                for (int z = p; z < q; z++) if (rev[z].Kind == "Del") into.Add(rev[z]);
                for (int z = p; z < q; z++) if (rev[z].Kind == "Add") into.Add(rev[z]);
                p = q;
            }
            return true;
        }
        private static List<DiffLine> Fold(List<DiffLine> all, int ctx)
        {
            bool[] keep = new bool[all.Count];
            for (int k = 0; k < all.Count; k++)
                if (all[k].Kind != "Same")
                    for (int z = Math.Max(0, k - ctx); z <= Math.Min(all.Count - 1, k + ctx); z++) keep[z] = true;
            List<DiffLine> r = new List<DiffLine>();
            int p = 0;
            while (p < all.Count)
            {
                if (keep[p]) { r.Add(all[p]); p++; continue; }
                int s = p; while (p < all.Count && !keep[p]) p++;
                DiffLine g = new DiffLine(); g.Kind = "Skip"; g.OldNo = ""; g.NewNo = ""; g.Sign = "";
                g.Text = (p - s) + (p - s == 1 ? " unchanged line" : " unchanged lines");
                r.Add(g);
            }
            return r;
        }
        private static DiffLine L(string kind, int o, int n, string text)
        {
            DiffLine d = new DiffLine();
            d.Kind = kind; d.OldNo = o > 0 ? o.ToString(CultureInfo.InvariantCulture) : ""; d.NewNo = n > 0 ? n.ToString(CultureInfo.InvariantCulture) : "";
            d.Sign = kind == "Add" ? "+" : kind == "Del" ? "-" : ""; d.Text = text.Replace("\t", "    ");
            return d;
        }
    }

    public static class Native
    {
        [System.Runtime.InteropServices.DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr h, int attr, ref int value, int size);
        [System.Runtime.InteropServices.DllImport("shell32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
        private static extern int SetCurrentProcessExplicitAppUserModelID(string id);
        public static void DarkTitleBar(IntPtr h, bool dark)
        {
            int v = dark ? 1 : 0;
            try { if (DwmSetWindowAttribute(h, 20, ref v, 4) != 0) DwmSetWindowAttribute(h, 19, ref v, 4); } catch (Exception) { }
        }
        public static void OwnTaskbarIcon(string id) { try { SetCurrentProcessExplicitAppUserModelID(id); } catch (Exception) { } }
    }

    public class Notify : INotifyPropertyChanged
    {
        public event PropertyChangedEventHandler PropertyChanged;
        protected void On(string n) { PropertyChangedEventHandler h = PropertyChanged; if (h != null) h(this, new PropertyChangedEventArgs(n)); }
    }

    public sealed class LogLine
    {
        public string Time { get; set; }
        public string Level { get; set; }
        public string Text { get; set; }
    }

    // One row in a tree or list. Ticking a folder ticks what is visible inside it.
    public sealed class Node : Notify
    {
        internal Picker Owner; internal Node Parent;
        private bool? check = false; private bool expanded = true; private bool visible = true; private bool selected; private string badge = ""; private string sub = ""; private string state = "";
        private readonly ObservableCollection<Node> children = new ObservableCollection<Node>();
        public string Name { get; set; }
        public bool IsFolder { get; set; }
        public object Tag { get; set; }
        public string Sub { get { return sub; } set { sub = value ?? ""; On("Sub"); } }
        public string State { get { return state; } set { state = value ?? ""; On("State"); } }
        public string Badge { get { return badge; } set { badge = value ?? ""; On("Badge"); } }
        public ObservableCollection<Node> Children { get { return children; } }
        public bool IsExpanded { get { return expanded; } set { if (expanded != value) { expanded = value; On("IsExpanded"); } } }
        public bool IsVisible { get { return visible; } set { if (visible != value) { visible = value; On("IsVisible"); } } }
        public bool IsSelected { get { return selected; } set { if (selected != value) { selected = value; On("IsSelected"); } } }
        public bool? IsChecked
        {
            get { return check; }
            set
            {
                bool v = value == true;
                SetDown(this, v);
                for (Node p = this; p != null; p = p.Parent) p.Recalc();
                if (Owner != null) Owner.Raise();
            }
        }
        internal static void SetDown(Node n, bool v)
        {
            if (!n.IsFolder) { n.SetCheck(v); return; }
            foreach (Node c in n.children) if (c.visible) SetDown(c, v);
            n.Recalc();
        }
        internal void SetCheck(bool? v) { if (check != v) { check = v; On("IsChecked"); } }
        internal void Recalc()
        {
            if (!IsFolder) return;
            int on = 0, off = 0; bool mixed = false;
            foreach (Node c in children) { if (c.check == null) mixed = true; else if (c.check == true) on++; else off++; }
            if (mixed || (on > 0 && off > 0)) SetCheck(null); else SetCheck(on > 0);
        }
    }

    public sealed class Picker
    {
        private readonly ObservableCollection<Node> roots = new ObservableCollection<Node>();
        private readonly Dictionary<string, Node> folders = new Dictionary<string, Node>(StringComparer.OrdinalIgnoreCase);
        private string filter = "";
        private bool hold;
        public event EventHandler Changed;
        public string Id { get; set; }
        public ObservableCollection<Node> Roots { get { return roots; } }
        public string Filter { get { return filter; } }
        internal void Raise() { if (hold) return; EventHandler h = Changed; if (h != null) h(this, EventArgs.Empty); }

        public void Clear() { roots.Clear(); folders.Clear(); Raise(); }

        public Node AddFolder(string path)
        {
            Node f; if (folders.TryGetValue(path, out f)) return f;
            int cut = path.LastIndexOf('/');
            Node parent = cut > 0 ? AddFolder(path.Substring(0, cut)) : null;
            f = new Node(); f.Name = cut >= 0 ? path.Substring(cut + 1) : path; f.IsFolder = true; f.Owner = this; f.Parent = parent; f.Tag = path;
            folders[path] = f;
            ObservableCollection<Node> into = parent == null ? roots : parent.Children;
            int at = 0; while (at < into.Count && into[at].IsFolder && string.Compare(into[at].Name, f.Name, StringComparison.OrdinalIgnoreCase) < 0) at++;
            into.Insert(at, f);
            return f;
        }
        public Node Add(string folder, string name, string sub, object tag)
        {
            Node n = new Node(); n.Name = name; n.Sub = sub; n.Tag = tag; n.Owner = this;
            folder = (folder ?? "").Trim('/');
            if (folder.Length == 0) roots.Add(n);
            else { Node f = AddFolder(folder); n.Parent = f; f.Children.Add(n); }
            return n;
        }
        public void Remove(Node n) { (n.Parent == null ? roots : n.Parent.Children).Remove(n); }

        public List<Node> Leaves() { List<Node> r = new List<Node>(); foreach (Node n in roots) Collect(n, r); return r; }
        private static void Collect(Node n, List<Node> r) { if (!n.IsFolder) { r.Add(n); return; } foreach (Node c in n.Children) Collect(c, r); }
        public List<Node> Checked() { List<Node> r = new List<Node>(); foreach (Node n in Leaves()) if (n.IsChecked == true) r.Add(n); return r; }
        public string[] CheckedNames() { List<Node> c = Checked(); string[] r = new string[c.Count]; for (int k = 0; k < r.Length; k++) r[k] = c[k].Name; return r; }
        public int CheckedCount { get { return Checked().Count; } }
        public int HiddenCheckedCount { get { int k = 0; foreach (Node n in Checked()) if (!n.IsVisible) k++; return k; } }
        public int Count { get { return Leaves().Count; } }
        public int VisibleCount { get { int k = 0; foreach (Node n in Leaves()) if (n.IsVisible) k++; return k; } }

        // Every word typed must match the name, the folder or the detail text.
        public void SetFilter(string text)
        {
            filter = (text ?? "").Trim();
            string[] words = filter.Split(new char[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
            foreach (Node n in roots) Apply(n, words, "");
        }
        private static bool Apply(Node n, string[] words, string path)
        {
            if (!n.IsFolder)
            {
                string hay = path + n.Name + " " + n.Sub + " " + n.State; bool ok = true;
                foreach (string w in words) if (hay.IndexOf(w, StringComparison.OrdinalIgnoreCase) < 0) { ok = false; break; }
                n.IsVisible = ok; return ok;
            }
            bool any = false;
            foreach (Node c in n.Children) if (Apply(c, words, path + n.Name + "/")) any = true;
            n.IsVisible = any; if (any && words.Length > 0) n.IsExpanded = true;
            return any;
        }
        public void CheckVisible(bool on)
        {
            hold = true;
            try { foreach (Node n in roots) if (n.IsVisible) { Node.SetDown(n, on); } } finally { hold = false; }
            Raise();
        }
        public void CheckOnly(IEnumerable names)
        {
            HashSet<string> want = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (names != null) foreach (object o in names) if (o != null) want.Add(o.ToString());
            hold = true;
            try { foreach (Node n in Leaves()) n.SetCheck(want.Contains(n.Name)); foreach (Node r in roots) Up(r); } finally { hold = false; }
            Raise();
        }
        private static void Up(Node n) { if (!n.IsFolder) return; foreach (Node c in n.Children) Up(c); n.Recalc(); }
        public void ExpandAll(bool on) { foreach (Node n in roots) Ex(n, on); }
        private static void Ex(Node n, bool on) { if (!n.IsFolder) return; n.IsExpanded = on; foreach (Node c in n.Children) Ex(c, on); }
    }

    public sealed class ChangeItem
    {
        public string Path { get; set; }
        public string FileName { get; set; }
        public string Folder { get; set; }
        public string Kind { get; set; }     // add, edit, delete
        public string KindLabel { get; set; }
        public string OldText { get; set; }
        public string NewText { get; set; }
        public string ExpectedId { get; set; }
        public string Stat { get; set; }
        public string Note { get; set; }
        public DiffResult Diff { get; set; }
    }
}
'@
if (-not ('AdfTool.Json' -as [type])) {
    if ($PSVersionTable.PSVersion.Major -ge 6) { Add-Type -TypeDefinition $script:TypeSource }
    else { Add-Type -TypeDefinition $script:TypeSource -ReferencedAssemblies 'System.Core' }
}

# -----------------------------------------------------------------
# Azure DevOps access. Loaded here and inside every background job.
# -----------------------------------------------------------------
$script:Lib = {
$ErrorActionPreference = 'Stop'
$ProgressPreference    = 'SilentlyContinue'
Add-Type -AssemblyName System.Net.Http
# Windows PowerShell 5.1 can default to TLS 1.0 and two connections per site. Azure DevOps needs TLS 1.2.
if ($PSVersionTable.PSVersion.Major -lt 6) {
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    if ([Net.ServicePointManager]::DefaultConnectionLimit -lt 24) { [Net.ServicePointManager]::DefaultConnectionLimit = 24 }
    try { [Net.WebRequest]::DefaultWebProxy.Credentials = [Net.CredentialCache]::DefaultNetworkCredentials } catch { }
}

function New-AdoClient {
    param([string]$Token)
    $h = New-Object System.Net.Http.HttpClientHandler
    $h.AllowAutoRedirect = $false     # a redirect means "please sign in", not data
    $h.AutomaticDecompression = [System.Net.DecompressionMethods]::GZip -bor [System.Net.DecompressionMethods]::Deflate
    $c = New-Object System.Net.Http.HttpClient($h)
    $c.Timeout = [TimeSpan]::FromSeconds(100)
    $c.DefaultRequestHeaders.Authorization = New-Object System.Net.Http.Headers.AuthenticationHeaderValue('Bearer', $Token)
    return $c
}

function Get-InnerMessage {
    param($Exception)
    $e = $Exception
    while ($e.InnerException) { $e = $e.InnerException }
    return $e.Message
}

function Resolve-AdoResponse {
    # Turns a response into @{ Bytes; NotFound; Next } or throws a readable error.
    param($Response, [switch]$AllowNotFound)
    $code  = [int]$Response.StatusCode
    $bytes = $Response.Content.ReadAsByteArrayAsync().GetAwaiter().GetResult()
    if ($code -eq 203 -or ($code -ge 300 -and $code -lt 400) -or $code -eq 401) {
        throw 'Azure DevOps did not accept the sign-in. Sign in again on the Connect page.'
    }
    if ($code -eq 404 -and $AllowNotFound) { return @{ Bytes = $null; NotFound = $true; Next = $null } }
    if ($code -ge 400) {
        $msg = ''
        try { $msg = [AdfTool.Json]::Text([AdfTool.Json]::Parse([Text.Encoding]::UTF8.GetString($bytes)), 'message') } catch { }
        if (-not $msg) { $msg = $Response.ReasonPhrase }
        throw "Azure DevOps returned $code. $msg"
    }
    $next = $null
    $vals = $null
    if ($Response.Headers.TryGetValues('x-ms-continuationtoken', [ref]$vals)) { $next = @($vals)[0] }
    return @{ Bytes = $bytes; NotFound = $false; Next = $next }
}

function Get-RetryDelay {
    # Seconds to wait before trying again, or -1 when the answer is final.
    param($Response, [int]$Try)
    $code = [int]$Response.StatusCode
    if ($Try -ge 4 -or -not ($code -eq 429 -or $code -ge 500)) { return -1 }
    $wait = [Math]::Pow(2, $Try)
    try { if ($Response.Headers.RetryAfter -and $Response.Headers.RetryAfter.Delta) { $wait = [Math]::Min(60, $Response.Headers.RetryAfter.Delta.TotalSeconds) } } catch { }
    return $wait
}

function Invoke-Ado {
    # One JSON call. GETs are retried on throttling, server errors and dropped connections.
    # A POST is only retried on 429, because after any other failure it may already have been applied.
    param($Client, [string]$Method = 'GET', [string]$Url, [string]$Body, [switch]$AllowNotFound)
    for ($try = 1; ; $try++) {
        $req = New-Object System.Net.Http.HttpRequestMessage((New-Object System.Net.Http.HttpMethod($Method)), $Url)
        $req.Headers.Accept.Add((New-Object System.Net.Http.Headers.MediaTypeWithQualityHeaderValue('application/json')))
        if ($Body) { $req.Content = New-Object System.Net.Http.StringContent($Body, [Text.Encoding]::UTF8, 'application/json') }
        try { $resp = $Client.SendAsync($req).GetAwaiter().GetResult() }
        catch {
            if ($Method -eq 'GET' -and $try -lt 4) { Start-Sleep -Seconds $try; continue }
            $unsure = $(if ($Method -ne 'GET') { ' The change may still have been applied: check the branch history before you try again.' })
            throw "Could not reach Azure DevOps. $(Get-InnerMessage $_.Exception)$unsure"
        }
        $wait = Get-RetryDelay $resp $try
        if ($wait -ge 0 -and ($Method -eq 'GET' -or [int]$resp.StatusCode -eq 429)) { Start-Sleep -Milliseconds ([int]($wait * 1000)); continue }
        if ($Method -ne 'GET' -and [int]$resp.StatusCode -ge 500) { throw "Azure DevOps returned $([int]$resp.StatusCode). The change may still have been applied: check the branch history before you try again." }
        $r = Resolve-AdoResponse $resp -AllowNotFound:$AllowNotFound
        if ($r.NotFound) { return $null }
        $json = [AdfTool.Json]::Parse([Text.Encoding]::UTF8.GetString($r.Bytes))
        if ($r.Next) { [AdfTool.Json]::Set($json, '__next', $r.Next) }
        return $json
    }
}

function Join-Query {
    param([System.Collections.IDictionary]$Q)
    (@($Q.Keys) | ForEach-Object { [Uri]::EscapeDataString([string]$_) + '=' + [Uri]::EscapeDataString([string]$Q[$_]) }) -join '&'
}

function Get-RepoUrl {
    param([string]$Root, [string]$Org, [string]$Project, [string]$Repo)
    "$Root/$([Uri]::EscapeDataString($Org))/$([Uri]::EscapeDataString($Project))/_apis/git/repositories/$([Uri]::EscapeDataString($Repo))"
}

function Get-BranchTip {
    # The filter is a prefix match, so "main" also returns "main-old". Only an exact name counts.
    param($Client, [string]$RepoUrl, [string]$Branch)
    $r = Invoke-Ado $Client -Url ("$RepoUrl/refs?" + (Join-Query ([ordered]@{ filter = "heads/$Branch"; 'api-version' = '7.1' })))
    foreach ($x in @($r.value)) { if ([string]$x.name -ceq "refs/heads/$Branch") { return [string]$x.objectId } }
    throw "Branch '$Branch' was not found in this repository."
}

function Get-FolderFiles {
    # JSON files under one ADF folder at an exact commit. A missing folder is empty; any other failure throws.
    param($Client, [string]$RepoUrl, [string]$Folder, [string]$Commit)
    $q = [ordered]@{ scopePath = "/$Folder"; recursionLevel = 'Full'; 'versionDescriptor.version' = $Commit; 'versionDescriptor.versionType' = 'commit'; 'api-version' = '7.1' }
    do {
        $r = Invoke-Ado $Client -Url ("$RepoUrl/items?" + (Join-Query $q)) -AllowNotFound
        if ($null -eq $r) { return }
        foreach ($i in @($r.value)) {
            if ([AdfTool.Json]::Get($i, 'isFolder') -eq $true -or [AdfTool.Json]::Text($i, 'gitObjectType') -eq 'tree') { continue }
            $p = [string]$i.path
            if ($p -match "^/$Folder/.+\.json$") { [pscustomobject]@{ Folder = $Folder; Path = $p; ObjectId = [AdfTool.Json]::Text($i, 'objectId') } }
        }
        $next = [AdfTool.Json]::Text($r, '__next')
        if ($next) { $q['continuationToken'] = $next }
    } while ($next)
}

function Receive-Files {
    # Downloads many files at once. Calls $OnFile with each file and its bytes (or an error).
    param($Client, [string]$RepoUrl, [string]$Commit, [array]$Files, $Sync, [scriptblock]$OnFile, [int]$Parallel = 12)
    $queue = New-Object 'System.Collections.Generic.Queue[object]'
    foreach ($f in $Files) { $queue.Enqueue(@{ File = $f; Try = 0; Error = '' }) }
    $live = New-Object 'System.Collections.Generic.List[object]'
    while ($queue.Count -gt 0 -or $live.Count -gt 0) {
        if ($Sync.Cancel) { throw 'Cancelled.' }
        while ($queue.Count -gt 0 -and $live.Count -lt $Parallel) {
            $j = $queue.Dequeue(); $j.Try++
            $q = [ordered]@{ path = $j.File.Path; download = 'true'; 'versionDescriptor.version' = $Commit; 'versionDescriptor.versionType' = 'commit'; 'api-version' = '7.1' }
            $j.Task = $Client.GetAsync("$RepoUrl/items?" + (Join-Query $q))
            $live.Add($j)
        }
        $tasks = [System.Threading.Tasks.Task[]]@($live | ForEach-Object { $_.Task })
        $n = -1
        try { $n = [System.Threading.Tasks.Task]::WaitAny($tasks, 400) } catch { }
        if ($n -lt 0) { continue }
        $j = $live[$n]; $live.RemoveAt($n)
        if ($j.Task.IsFaulted -or $j.Task.IsCanceled) {
            $m = 'timed out'; if ($j.Task.Exception) { $m = Get-InnerMessage $j.Task.Exception }
            if ($j.Try -lt 4) { Start-Sleep -Milliseconds (300 * $j.Try); $queue.Enqueue($j) } else { & $OnFile $j.File $null $m }
            continue
        }
        $wait = Get-RetryDelay $j.Task.Result $j.Try
        if ($wait -ge 0) { Start-Sleep -Milliseconds ([int]($wait * 1000)); $queue.Enqueue($j); continue }
        $bytes = $null; $err = ''
        try { $bytes = (Resolve-AdoResponse $j.Task.Result).Bytes } catch { $err = $_.Exception.Message; if ($err -like '*sign-in*') { throw } }
        & $OnFile $j.File $bytes $err
    }
}

function Get-ScheduleText {
    param($Json)
    $tp = [AdfTool.Json]::Get($Json, 'properties.typeProperties')
    $r  = [AdfTool.Json]::Get($tp, 'recurrence')
    if ($null -eq $r) { $r = $tp }
    $f = [AdfTool.Json]::Text($r, 'frequency')
    if (-not $f) { return '' }
    $n = [AdfTool.Json]::Text($r, 'interval')
    $t = $(if ($n -eq '1' -or -not $n) { "every $($f.ToLower())" } else { "every $n $($f.ToLower())s" })
    $hrs = @([AdfTool.Json]::Get($r, 'schedule.hours')   | Where-Object { $null -ne $_ })
    $min = @([AdfTool.Json]::Get($r, 'schedule.minutes') | Where-Object { $null -ne $_ })
    if ($hrs.Count -gt 0 -and $hrs.Count * [Math]::Max(1, $min.Count) -le 4) {
        if ($min.Count -eq 0) { $min = @(0) }
        $at = foreach ($h in $hrs) { foreach ($m in $min) { '{0:D2}:{1:D2}' -f [int]$h, [int]$m } }
        $t += ' at ' + ($at -join ', ')
    }
    return $t
}

function New-AdfResource {
    # One loaded file plus everything the pages need to know about it.
    param([string]$Type, [string]$Path, [string]$ObjectId, [string]$Raw, [string]$ReadError)
    $o = [pscustomobject]@{
        Type = $Type; Name = [IO.Path]::GetFileNameWithoutExtension($Path); Path = $Path; ObjectId = $ObjectId; Raw = $Raw; Json = $null; Error = $ReadError
        Folder = ''; TriggerType = ''; Schedule = ''; RuntimeState = ''; Pipelines = @(); LinkedService = ''; IntegrationRuntime = ''; Refs = @()
    }
    $o.Raw = $o.Raw.TrimStart([char]0xFEFF)
    if ($ReadError) { return $o }
    try { $o.Json = [AdfTool.Json]::Parse($Raw) }
    catch {
        $o.Error = Get-InnerMessage $_.Exception
        # Still learn what it points at, so nothing it uses is ever called an orphan.
        $o.Refs = @([regex]::Matches($Raw, '"referenceName"\s*:\s*"((?:[^"\\]|\\.)*)"') | ForEach-Object { 'Any|' + $_.Groups[1].Value } | Select-Object -Unique)
        return $o
    }
    $j = $o.Json
    $o.Refs   = @([AdfTool.Json]::References($j))
    $o.Folder = [AdfTool.Json]::Text($j, 'properties.folder.name')
    switch ($Type) {
        'trigger' {
            $o.TriggerType  = [AdfTool.Json]::Text($j, 'properties.type')
            $o.RuntimeState = [AdfTool.Json]::Text($j, 'properties.runtimeState')
            $o.Schedule     = Get-ScheduleText $j
            $names = @()
            foreach ($p in @([AdfTool.Json]::Get($j, 'properties.pipelines'))) { $n = [AdfTool.Json]::Text($p, 'pipelineReference.referenceName'); if ($n) { $names += $n } }
            $n = [AdfTool.Json]::Text($j, 'properties.pipeline.pipelineReference.referenceName'); if ($n) { $names += $n }
            $o.Pipelines = $names
        }
        'dataset'       { $o.LinkedService = [AdfTool.Json]::Text($j, 'properties.linkedServiceName.referenceName') }
        'linkedService' {
            $o.IntegrationRuntime = [AdfTool.Json]::Text($j, 'properties.connectVia.referenceName')
            if (-not $o.IntegrationRuntime) { $o.IntegrationRuntime = 'AutoResolveIntegrationRuntime' }
        }
    }
    return $o
}
}
. $script:Lib

# Each job runs in a background runspace with the functions above loaded, so the window never freezes.
$script:Jobs = @{}

$script:Jobs.SignIn = {
    param($Sync)
    Import-Module Az.Accounts -ErrorAction Stop
    # Process scope: these only affect this window, never your saved Az settings.
    try { $null = Update-AzConfig -LoginExperienceV2 Off -Scope Process -ErrorAction Stop } catch { }
    try { $null = Update-AzConfig -EnableLoginByWam (-not $Sync.UseBrowser) -Scope Process -ErrorAction Stop } catch { $Sync.Note = 'This Az.Accounts version has no Windows sign-in box, so the browser was used.' }
    $tenant = @{}; if ($Sync.TenantId) { $tenant.TenantId = $Sync.TenantId }
    $null = Connect-AzAccount @tenant -ErrorAction Stop -WarningAction SilentlyContinue
}

$script:Jobs.Orgs = {
    param($Sync)
    $c = New-AdoClient $Sync.Token
    $me = Invoke-Ado $c -Url "$($Sync.VsspsRoot)/_apis/profile/profiles/me?api-version=7.1"
    $a  = Invoke-Ado $c -Url "$($Sync.VsspsRoot)/_apis/accounts?memberId=$($me.id)&api-version=7.1"
    $Sync.Result = @($a.value | ForEach-Object { [string]$_.accountName } | Sort-Object)
}

$script:Jobs.Projects = {
    param($Sync)
    $c = New-AdoClient $Sync.Token
    $r = Invoke-Ado $c -Url "$($Sync.AdoRoot)/$([Uri]::EscapeDataString($Sync.Org))/_apis/projects?stateFilter=wellFormed&`$top=1000&api-version=7.1"
    $Sync.Result = @($r.value | ForEach-Object { [string]$_.name } | Sort-Object)
}

$script:Jobs.Repos = {
    param($Sync)
    $c = New-AdoClient $Sync.Token
    $r = Invoke-Ado $c -Url "$($Sync.AdoRoot)/$([Uri]::EscapeDataString($Sync.Org))/$([Uri]::EscapeDataString($Sync.Project))/_apis/git/repositories?api-version=7.1"
    $Sync.Result = @($r.value | ForEach-Object { [string]$_.name } | Sort-Object)
}

$script:Jobs.Branches = {
    param($Sync)
    $c = New-AdoClient $Sync.Token
    $u = Get-RepoUrl $Sync.AdoRoot $Sync.Org $Sync.Project $Sync.Repo
    $names = @(); $next = ''
    do {
        $q = [ordered]@{ filter = 'heads/'; 'api-version' = '7.1' }
        if ($next) { $q['continuationToken'] = $next }
        $r = Invoke-Ado $c -Url ("$u/refs?" + (Join-Query $q))
        $names += @($r.value | ForEach-Object { ([string]$_.name) -replace '^refs/heads/', '' })
        $next = [AdfTool.Json]::Text($r, '__next')
    } while ($next)
    $Sync.Result = @($names | Sort-Object)
}

$script:Jobs.Load = {
    param($Sync)
    $c   = New-AdoClient $Sync.Token
    $u   = Get-RepoUrl $Sync.AdoRoot $Sync.Org $Sync.Project $Sync.Repo
    $tip = Get-BranchTip $c $u $Sync.Branch
    $files = New-Object 'System.Collections.Generic.List[object]'
    foreach ($folder in $Sync.Folders) {
        if ($Sync.Cancel) { throw 'Cancelled.' }
        $Sync.Text = "Listing $folder files"
        foreach ($f in @(Get-FolderFiles $c $u $folder $tip)) { $files.Add($f) }
    }
    $Sync.Total = $files.Count
    $out  = New-Object 'System.Collections.Generic.List[object]'
    $need = New-Object 'System.Collections.Generic.List[object]'
    $utf  = New-Object System.Text.UTF8Encoding($false)
    foreach ($f in $files) {
        if ($Sync.Cancel) { throw 'Cancelled.' }
        # A cached copy counts only when its git id matches exactly.
        $hit = $false
        if ($f.ObjectId -match '^[0-9a-f]{40}$') {
            $cp = [IO.Path]::Combine($Sync.CacheDir, $f.ObjectId.Substring(0, 2), $f.ObjectId.Substring(2))
            if ([IO.File]::Exists($cp)) {
                try {
                    $b = [IO.File]::ReadAllBytes($cp)
                    if ([AdfTool.Git]::BlobId($b) -eq $f.ObjectId) { $out.Add((New-AdfResource $f.Folder $f.Path $f.ObjectId $utf.GetString($b) '')); $hit = $true; $Sync.Hits++; $Sync.Processed++ }
                } catch { $hit = $false }
            }
        }
        if (-not $hit) { $need.Add($f) }
        $Sync.Text = 'Reading files'
    }
    $Sync.Text = 'Downloading files'
    if ($need.Count -gt 0) {
        Receive-Files $c $u $tip $need.ToArray() $Sync {
            param($File, $Bytes, $Err)
            if ($Err) { $Sync.Log.Add("$($File.Path) could not be downloaded: $Err") | Out-Null; $out.Add((New-AdfResource $File.Folder $File.Path $File.ObjectId '' "Could not be downloaded. $Err")) }
            else {
                $out.Add((New-AdfResource $File.Folder $File.Path $File.ObjectId $utf.GetString($Bytes) ''))
                if ([AdfTool.Git]::BlobId($Bytes) -eq $File.ObjectId) {
                    try {
                        $dir = [IO.Path]::Combine($Sync.CacheDir, $File.ObjectId.Substring(0, 2))
                        $null = [IO.Directory]::CreateDirectory($dir)
                        [IO.File]::WriteAllBytes([IO.Path]::Combine($dir, $File.ObjectId.Substring(2)), $Bytes)
                    } catch { }
                }
            }
            $Sync.Processed++; $Sync.Text = "Downloading $($File.Folder) files"
        }
    }
    $Sync.Result = $out.ToArray()
    $Sync.Tip = $tip
}

$script:Jobs.Commit = {
    param($Sync)
    $c = New-AdoClient $Sync.Token
    $u = Get-RepoUrl $Sync.AdoRoot $Sync.Org $Sync.Project $Sync.Repo
    $Sync.Text = 'Checking for newer changes in Git'
    $tip     = Get-BranchTip $c $u $Sync.Branch
    $folders = @($Sync.Changes | ForEach-Object { $_.Folder } | Select-Object -Unique)
    $now = @{}
    foreach ($f in $folders) { foreach ($i in @(Get-FolderFiles $c $u $f $tip)) { $now[$i.Path] = $i.ObjectId } }

    # Stop if anything about to be written changed in Git after it was loaded.
    $clash = @()
    foreach ($x in $Sync.Changes) {
        if ($x.Kind -eq 'add') { if ($now.ContainsKey($x.Path)) { $clash += "$($x.Path) already exists in Git" } }
        elseif (-not $now.ContainsKey($x.Path)) { $clash += "$($x.Path) was deleted in Git" }
        elseif ($now[$x.Path] -ne $x.ExpectedId) { $clash += "$($x.Path) was changed in Git" }
    }
    # A delete also depends on files that are not being written: a newer commit may have started using it.
    if (@($Sync.Changes | Where-Object { $_.Kind -eq 'delete' }).Count -gt 0 -and $tip -ne $Sync.BaseTip) { $clash += 'The branch has new commits since you loaded it, and one of them might use what you are deleting' }
    if ($clash.Count -gt 0) { $Sync.Conflicts = $clash; return }
    $Sync.PushedOn = $tip

    $Sync.Text = "Committing $(@($Sync.Changes).Count) file(s)"
    $list = foreach ($x in $Sync.Changes) {
        $e = [ordered]@{ changeType = $x.Kind; item = [ordered]@{ path = $x.Path } }
        if ($x.Kind -ne 'delete') { $e.newContent = [ordered]@{ content = $x.NewText; contentType = 'rawtext' } }
        $e
    }
    $body = [ordered]@{
        refUpdates = @([ordered]@{ name = "refs/heads/$($Sync.Branch)"; oldObjectId = $tip })
        commits    = @([ordered]@{ comment = $Sync.Message; changes = @($list) })
    }
    $r = Invoke-Ado $c -Method POST -Url "$u/pushes?api-version=7.1" -Body ([AdfTool.Json]::Write($body, '', ''))
    $new = [AdfTool.Json]::Text(@($r.refUpdates)[0], 'newObjectId')
    if (-not $new) { $new = [AdfTool.Json]::Text(@($r.commits)[0], 'commitId') }
    $Sync.CommitId = $new

    # Learn the new file ids so the next edit is compared with what is really in Git.
    $Sync.Text = 'Refreshing file versions'
    $ids = @{}
    try { foreach ($f in $folders) { foreach ($i in @(Get-FolderFiles $c $u $f $new)) { $ids[$i.Path] = $i.ObjectId } } }
    catch { $Sync.Log.Add("The commit worked, but the new file versions could not be read: $($_.Exception.Message)") | Out-Null }
    $Sync.Ids = $ids
}

# -----------------------------------------------------------------
# Interface (WPF)
# -----------------------------------------------------------------
# ---- reusable list card: title, count, filter box, select all / clear, tree or list ----
function Get-PickerXaml {
    param([string]$Id, [string]$Title, [string]$Hint = 'Filter by name or folder', [switch]$Single, [string]$Attr = '', [string]$Extra = '')
    $body = if ($Single) { "<ListBox x:Name=`"${Id}List`" ItemTemplate=`"{StaticResource ListNode}`" ItemContainerStyle=`"{StaticResource NodeRow}`"/>" }
            else { "<TreeView x:Name=`"${Id}Tree`" ItemTemplate=`"{StaticResource TreeNode}`"/>" }
    $btns = if ($Single) { '' } else { "<Button x:Name=`"${Id}All`" Grid.Column=`"1`" Style=`"{StaticResource Subtle}`" Content=`"Select all`" Margin=`"6,0,0,0`"/><Button x:Name=`"${Id}None`" Grid.Column=`"2`" Style=`"{StaticResource Subtle}`" Content=`"Clear`"/>" }
    @"
<Border Style="{StaticResource Card}" Padding="0" $Attr>
  <Grid>
    <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
    <DockPanel Margin="14,12,14,8" LastChildFill="True">
      <TextBlock x:Name="${Id}Count" DockPanel.Dock="Right" Style="{StaticResource Quiet}" VerticalAlignment="Center"/>
      <TextBlock x:Name="${Id}Title" Text="$Title" Style="{StaticResource H2}" TextTrimming="CharacterEllipsis"/>
    </DockPanel>
    <Grid Grid.Row="1" Margin="14,0,8,8">
      <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/><ColumnDefinition Width="Auto"/><ColumnDefinition Width="6"/></Grid.ColumnDefinitions>
      <TextBox x:Name="${Id}Search" Tag="$Hint" Style="{StaticResource Search}" AutomationProperties.Name="Filter $Title"/>
      $btns$Extra
    </Grid>
    <Border Grid.Row="2" BorderBrush="{DynamicResource Stroke}" BorderThickness="0,1,0,0">
      <Grid>
        $body
        <TextBlock x:Name="${Id}Empty" Style="{StaticResource Quiet}" HorizontalAlignment="Center" VerticalAlignment="Center" TextWrapping="Wrap" TextAlignment="Center" Margin="20" Visibility="Collapsed"/>
      </Grid>
    </Border>
  </Grid>
</Border>
"@
}

function Get-PageHead { param([string]$Title, [string]$Text) "<StackPanel Margin=`"0,0,0,16`"><TextBlock Text=`"$Title`" Style=`"{StaticResource H1}`"/><TextBlock Text=`"$Text`" Style=`"{StaticResource Quiet}`" TextWrapping=`"Wrap`" MaxWidth=`"820`" HorizontalAlignment=`"Left`" Margin=`"0,3,0,0`"/></StackPanel>" }

function Get-PageXaml {
    param([string]$Id, [string]$Title, [string]$Text, [string]$Body, [string]$Actions)
    @"
<Grid x:Name="Pg$Id" Visibility="Collapsed">
  <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
  $(Get-PageHead $Title $Text)
  <Grid Grid.Row="1">$Body</Grid>
  <DockPanel Grid.Row="2" Margin="0,14,0,0" LastChildFill="True">$Actions</DockPanel>
</Grid>
"@
}

$xamlRes = @'
<Window.Resources>
  <BooleanToVisibilityConverter x:Key="B2V"/>
  <FontFamily x:Key="Mono">Cascadia Mono, Consolas, Courier New</FontFamily>

  <Style x:Key="Focus"><Setter Property="Control.Template"><Setter.Value><ControlTemplate><Rectangle Margin="-2" RadiusX="6" RadiusY="6" StrokeThickness="2" Stroke="{DynamicResource Accent}"/></ControlTemplate></Setter.Value></Setter></Style>

  <Style TargetType="TextBlock"><Setter Property="Foreground" Value="{DynamicResource Text}"/></Style>
  <Style x:Key="H1" TargetType="TextBlock"><Setter Property="Foreground" Value="{DynamicResource Text}"/><Setter Property="FontSize" Value="22"/><Setter Property="FontWeight" Value="SemiBold"/></Style>
  <Style x:Key="H2" TargetType="TextBlock"><Setter Property="Foreground" Value="{DynamicResource Text}"/><Setter Property="FontSize" Value="14"/><Setter Property="FontWeight" Value="SemiBold"/></Style>
  <Style x:Key="Quiet" TargetType="TextBlock"><Setter Property="Foreground" Value="{DynamicResource Text2}"/></Style>
  <Style x:Key="Lbl" TargetType="TextBlock"><Setter Property="Foreground" Value="{DynamicResource Text2}"/><Setter Property="Margin" Value="0,0,0,5"/></Style>
  <Style x:Key="Card" TargetType="Border"><Setter Property="Background" Value="{DynamicResource Surface}"/><Setter Property="BorderBrush" Value="{DynamicResource Stroke}"/><Setter Property="BorderThickness" Value="1"/><Setter Property="CornerRadius" Value="8"/><Setter Property="Padding" Value="18,16"/></Style>
  <Style x:Key="Ico" TargetType="Path"><Setter Property="Width" Value="16"/><Setter Property="Height" Value="16"/><Setter Property="Stretch" Value="Uniform"/><Setter Property="StrokeThickness" Value="1.5"/><Setter Property="StrokeStartLineCap" Value="Round"/><Setter Property="StrokeEndLineCap" Value="Round"/><Setter Property="StrokeLineJoin" Value="Round"/><Setter Property="Stroke" Value="{DynamicResource Text2}"/></Style>

  <Geometry x:Key="GLink">M9 15 L15 9 M10.5 6.5 L12.5 4.5 A4.2 4.2 0 0 1 19.5 11.5 L17.5 13.5 M13.5 17.5 L11.5 19.5 A4.2 4.2 0 0 1 4.5 12.5 L6.5 10.5</Geometry>
  <Geometry x:Key="GEdit">M4 6 H20 M4 12 H12 M4 18 H9 M13.5 19.5 L14.2 16.5 L19.5 11.2 L21.8 13.5 L16.5 18.8 Z</Geometry>
  <Geometry x:Key="GPlus">M12 4 A8 8 0 1 0 12 20 A8 8 0 1 0 12 4 M12 8.5 V15.5 M8.5 12 H15.5</Geometry>
  <Geometry x:Key="GCopy">M9 9 H20 V20 H9 Z M15 9 V4 H4 V15 H9</Geometry>
  <Geometry x:Key="GPower">M12 3.5 V11 M7.2 6.8 A7.5 7.5 0 1 0 16.8 6.8</Geometry>
  <Geometry x:Key="GDb">M5 6 A7 2.8 0 1 0 19 6 A7 2.8 0 1 0 5 6 M5 6 V18 A7 2.8 0 0 0 19 18 V6 M5 12 A7 2.8 0 0 0 19 12</Geometry>
  <Geometry x:Key="GServer">M4 4.5 H20 V11 H4 Z M4 13 H20 V19.5 H4 Z M7.5 7.8 H8.5 M7.5 16.3 H8.5</Geometry>
  <Geometry x:Key="GExport">M12 4 V15 M7.5 10.5 L12 15 L16.5 10.5 M4.5 19.5 H19.5</Geometry>
  <Geometry x:Key="GTrash">M4.5 7 H19.5 M9 7 V4 H15 V7 M6.5 7 L7.5 20 H16.5 L17.5 7</Geometry>
  <Geometry x:Key="GTag">M4 4 H12 L20.5 12.5 L12.5 20.5 L4 12 Z M8.2 8.2 H8.4</Geometry>
  <Geometry x:Key="GTimer">M12 6 A7.5 7.5 0 1 0 12 21 A7.5 7.5 0 1 0 12 6 M12 10 V13.8 L14.5 15.5 M9.5 3 H14.5</Geometry>
  <Geometry x:Key="GTheme">M12 4 A8 8 0 1 0 12 20 A8 8 0 1 0 12 4 M12 4 V20 M12 8 H17.5 M12 12 H19.8 M12 16 H17.5</Geometry>
  <Geometry x:Key="GLeft">M19 12 H5 M11 6 L5 12 L11 18</Geometry>
  <Geometry x:Key="GRight">M5 12 H19 M13 6 L19 12 L13 18</Geometry>
  <Geometry x:Key="GLog">M4 5 H20 V19 H4 Z M7.5 9.5 L10 12 L7.5 14.5 M12 15 H16</Geometry>

  <!-- buttons -->
  <Style x:Key="BtnBase" TargetType="Button">
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus}"/><Setter Property="Cursor" Value="Hand"/><Setter Property="Padding" Value="14,6"/><Setter Property="MinHeight" Value="32"/><Setter Property="BorderThickness" Value="1"/><Setter Property="VerticalAlignment" Value="Center"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border x:Name="b" CornerRadius="5" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="{TemplateBinding HorizontalContentAlignment}" VerticalAlignment="Center" RecognizesAccessKey="True"/></Border>
      <ControlTemplate.Triggers><Trigger Property="IsEnabled" Value="False"><Setter TargetName="b" Property="Opacity" Value="0.45"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style TargetType="Button" BasedOn="{StaticResource BtnBase}">
    <Setter Property="Background" Value="{DynamicResource Surface}"/><Setter Property="BorderBrush" Value="{DynamicResource StrokeStrong}"/><Setter Property="Foreground" Value="{DynamicResource Text}"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource Hover}"/></Trigger><Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource Pressed}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Primary" TargetType="Button" BasedOn="{StaticResource BtnBase}">
    <Setter Property="Background" Value="{DynamicResource Accent}"/><Setter Property="BorderBrush" Value="{DynamicResource Accent}"/><Setter Property="Foreground" Value="{DynamicResource OnAccent}"/><Setter Property="FontWeight" Value="SemiBold"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource AccentHover}"/><Setter Property="BorderBrush" Value="{DynamicResource AccentHover}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="DangerBtn" TargetType="Button" BasedOn="{StaticResource BtnBase}">
    <Setter Property="Background" Value="{DynamicResource Danger}"/><Setter Property="BorderBrush" Value="{DynamicResource Danger}"/><Setter Property="Foreground" Value="{DynamicResource OnDanger}"/><Setter Property="FontWeight" Value="SemiBold"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource DangerHover}"/><Setter Property="BorderBrush" Value="{DynamicResource DangerHover}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="DangerLine" TargetType="Button" BasedOn="{StaticResource BtnBase}">
    <Setter Property="Background" Value="Transparent"/><Setter Property="BorderBrush" Value="{DynamicResource StrokeStrong}"/><Setter Property="Foreground" Value="{DynamicResource DangerText}"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource DangerSoft}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Subtle" TargetType="Button" BasedOn="{StaticResource BtnBase}">
    <Setter Property="Background" Value="Transparent"/><Setter Property="BorderBrush" Value="Transparent"/><Setter Property="Foreground" Value="{DynamicResource AccentText}"/><Setter Property="Padding" Value="8,5"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource Hover}"/></Trigger></Style.Triggers>
  </Style>

  <!-- text boxes -->
  <Style TargetType="TextBox">
    <Setter Property="Background" Value="{DynamicResource Surface}"/><Setter Property="Foreground" Value="{DynamicResource Text}"/><Setter Property="CaretBrush" Value="{DynamicResource Text}"/><Setter Property="SelectionBrush" Value="{DynamicResource Accent}"/><Setter Property="BorderBrush" Value="{DynamicResource StrokeStrong}"/><Setter Property="BorderThickness" Value="1"/><Setter Property="Padding" Value="8,5"/><Setter Property="MinHeight" Value="32"/><Setter Property="VerticalContentAlignment" Value="Center"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="TextBox">
      <Border x:Name="b" CornerRadius="5" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}">
        <Grid><TextBlock x:Name="ph" Text="{TemplateBinding Tag}" Foreground="{DynamicResource Text3}" Margin="{TemplateBinding Padding}" Padding="2,0" VerticalAlignment="{TemplateBinding VerticalContentAlignment}" IsHitTestVisible="False" Visibility="Collapsed" TextTrimming="CharacterEllipsis"/><ScrollViewer x:Name="PART_ContentHost" VerticalAlignment="{TemplateBinding VerticalContentAlignment}"/></Grid></Border>
      <ControlTemplate.Triggers>
        <Trigger Property="Text" Value=""><Setter TargetName="ph" Property="Visibility" Value="Visible"/></Trigger>
        <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="b" Property="BorderBrush" Value="{DynamicResource Accent}"/></Trigger>
        <Trigger Property="IsEnabled" Value="False"><Setter TargetName="b" Property="Opacity" Value="0.5"/></Trigger>
      </ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Search" TargetType="TextBox" BasedOn="{StaticResource {x:Type TextBox}}"><Setter Property="Background" Value="{DynamicResource Bg}"/><Setter Property="BorderBrush" Value="{DynamicResource Stroke}"/></Style>

  <!-- combo box -->
  <Style TargetType="ComboBoxItem"><Setter Property="Foreground" Value="{DynamicResource Text}"/><Setter Property="FocusVisualStyle" Value="{x:Null}"/><Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ComboBoxItem"><Border x:Name="b" CornerRadius="4" Padding="9,6" Margin="4,1" Background="Transparent"><ContentPresenter/></Border><ControlTemplate.Triggers><Trigger Property="IsHighlighted" Value="True"><Setter TargetName="b" Property="Background" Value="{DynamicResource Hover}"/></Trigger><Trigger Property="IsSelected" Value="True"><Setter TargetName="b" Property="Background" Value="{DynamicResource AccentSoft}"/></Trigger></ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter></Style>
  <Style TargetType="ComboBox">
    <Setter Property="Foreground" Value="{DynamicResource Text}"/><Setter Property="Background" Value="{DynamicResource Surface}"/><Setter Property="BorderBrush" Value="{DynamicResource StrokeStrong}"/><Setter Property="MinHeight" Value="32"/><Setter Property="MaxDropDownHeight" Value="340"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ComboBox"><Grid>
      <ToggleButton x:Name="tb" Focusable="False" ClickMode="Press" IsChecked="{Binding IsDropDownOpen, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}"><ToggleButton.Template><ControlTemplate TargetType="ToggleButton"><Border Background="Transparent"/></ControlTemplate></ToggleButton.Template></ToggleButton>
      <Border x:Name="b" IsHitTestVisible="False" CornerRadius="5" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1"><DockPanel><Path DockPanel.Dock="Right" Data="M0 0 L4 4 L8 0" Stroke="{DynamicResource Text2}" StrokeThickness="1.4" Margin="8,2,11,0" VerticalAlignment="Center"/><ContentPresenter x:Name="cp" Content="{TemplateBinding SelectionBoxItem}" ContentTemplate="{TemplateBinding SelectionBoxItemTemplate}" Margin="10,0,0,0" VerticalAlignment="Center"/></DockPanel></Border>
      <TextBox x:Name="PART_EditableTextBox" Visibility="Collapsed" Margin="1,1,28,1" BorderThickness="0" Background="Transparent" MinHeight="0" Padding="7,0"/>
      <Popup x:Name="PART_Popup" IsOpen="{TemplateBinding IsDropDownOpen}" AllowsTransparency="True" Placement="Bottom" Focusable="False"><Border Background="{DynamicResource Surface}" BorderBrush="{DynamicResource StrokeStrong}" BorderThickness="1" CornerRadius="6" Margin="0,3,0,0" MinWidth="{Binding ActualWidth, RelativeSource={RelativeSource TemplatedParent}}" MaxHeight="{TemplateBinding MaxDropDownHeight}"><ScrollViewer Margin="0,4"><ItemsPresenter KeyboardNavigation.DirectionalNavigation="Contained"/></ScrollViewer></Border></Popup></Grid>
      <ControlTemplate.Triggers>
        <Trigger Property="IsEditable" Value="True"><Setter TargetName="PART_EditableTextBox" Property="Visibility" Value="Visible"/><Setter TargetName="cp" Property="Visibility" Value="Hidden"/></Trigger>
        <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Background" Value="{DynamicResource Hover}"/></Trigger>
        <Trigger Property="IsKeyboardFocusWithin" Value="True"><Setter TargetName="b" Property="BorderBrush" Value="{DynamicResource Accent}"/></Trigger>
        <Trigger Property="IsEnabled" Value="False"><Setter TargetName="b" Property="Opacity" Value="0.5"/><Setter TargetName="PART_EditableTextBox" Property="Opacity" Value="0.5"/></Trigger>
      </ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
  </Style>

  <!-- check box, radio, segmented choice -->
  <Style TargetType="CheckBox">
    <Setter Property="Foreground" Value="{DynamicResource Text}"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus}"/><Setter Property="Cursor" Value="Hand"/><Setter Property="VerticalAlignment" Value="Center"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="CheckBox"><Grid Background="Transparent"><Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
      <Border x:Name="b" Width="16" Height="16" CornerRadius="3" BorderThickness="1" BorderBrush="{DynamicResource Text3}" Background="{DynamicResource Surface}" VerticalAlignment="Center"><Grid><Path x:Name="ck" Data="M3 7.2 L5.8 10 L11 4.4" Stroke="{DynamicResource OnAccent}" StrokeThickness="1.8" StrokeStartLineCap="Round" StrokeEndLineCap="Round" Visibility="Collapsed"/><Rectangle x:Name="mx" Width="8" Height="2" Fill="{DynamicResource OnAccent}" Visibility="Collapsed"/></Grid></Border>
      <ContentPresenter Grid.Column="1" Margin="8,0,0,0" VerticalAlignment="Center"/></Grid>
      <ControlTemplate.Triggers>
        <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="BorderBrush" Value="{DynamicResource Accent}"/></Trigger>
        <Trigger Property="IsChecked" Value="True"><Setter TargetName="ck" Property="Visibility" Value="Visible"/><Setter TargetName="b" Property="Background" Value="{DynamicResource Accent}"/><Setter TargetName="b" Property="BorderBrush" Value="{DynamicResource Accent}"/></Trigger>
        <Trigger Property="IsChecked" Value="{x:Null}"><Setter TargetName="mx" Property="Visibility" Value="Visible"/><Setter TargetName="b" Property="Background" Value="{DynamicResource Accent}"/><Setter TargetName="b" Property="BorderBrush" Value="{DynamicResource Accent}"/></Trigger>
        <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.5"/></Trigger>
      </ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Seg" TargetType="RadioButton">
    <Setter Property="Foreground" Value="{DynamicResource Text2}"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus}"/><Setter Property="Cursor" Value="Hand"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RadioButton"><Border x:Name="b" CornerRadius="4" Padding="13,5" Margin="2" Background="Transparent" BorderThickness="1" BorderBrush="Transparent"><ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
      <ControlTemplate.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Foreground" Value="{DynamicResource Text}"/></Trigger><Trigger Property="IsChecked" Value="True"><Setter TargetName="b" Property="Background" Value="{DynamicResource Surface}"/><Setter TargetName="b" Property="BorderBrush" Value="{DynamicResource StrokeStrong}"/><Setter Property="Foreground" Value="{DynamicResource Text}"/><Setter Property="FontWeight" Value="SemiBold"/></Trigger></ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="SegBox" TargetType="Border"><Setter Property="Background" Value="{DynamicResource Pressed}"/><Setter Property="CornerRadius" Value="6"/><Setter Property="HorizontalAlignment" Value="Left"/></Style>

  <!-- navigation -->
  <Style x:Key="Nav" TargetType="RadioButton">
    <Setter Property="GroupName" Value="Nav"/><Setter Property="Foreground" Value="{DynamicResource Text}"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus}"/><Setter Property="Cursor" Value="Hand"/><Setter Property="Margin" Value="0,1"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RadioButton"><Border x:Name="b" CornerRadius="5" Background="Transparent" Height="34"><Grid><Rectangle x:Name="bar" Width="3" Height="16" RadiusX="1.5" RadiusY="1.5" Fill="{DynamicResource Accent}" HorizontalAlignment="Left" Visibility="Collapsed"/><StackPanel Orientation="Horizontal" Margin="13,0,8,0"><Path x:Name="i" Style="{StaticResource Ico}" Data="{Binding Tag, RelativeSource={RelativeSource TemplatedParent}}"/><ContentPresenter Margin="11,0,0,0" VerticalAlignment="Center"/></StackPanel></Grid></Border>
      <ControlTemplate.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Background" Value="{DynamicResource Hover}"/></Trigger><Trigger Property="IsChecked" Value="True"><Setter TargetName="b" Property="Background" Value="{DynamicResource Pressed}"/><Setter TargetName="bar" Property="Visibility" Value="Visible"/><Setter TargetName="i" Property="Stroke" Value="{DynamicResource AccentText}"/><Setter Property="FontWeight" Value="SemiBold"/></Trigger><Trigger Property="IsEnabled" Value="False"><Setter TargetName="b" Property="Opacity" Value="0.4"/></Trigger></ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="NavHead" TargetType="TextBlock"><Setter Property="Foreground" Value="{DynamicResource Text2}"/><Setter Property="FontSize" Value="12"/><Setter Property="Margin" Value="13,16,0,5"/></Style>

  <!-- scroll bars -->
  <Style x:Key="Thumb" TargetType="Thumb"><Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Thumb"><Border x:Name="b" CornerRadius="3" Background="{DynamicResource StrokeStrong}" Margin="3"/><ControlTemplate.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Background" Value="{DynamicResource Text3}"/></Trigger></ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter></Style>
  <Style x:Key="Page" TargetType="RepeatButton"><Setter Property="Focusable" Value="False"/><Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RepeatButton"><Border Background="Transparent"/></ControlTemplate></Setter.Value></Setter></Style>
  <Style TargetType="ScrollBar">
    <Setter Property="Width" Value="12"/><Setter Property="MinWidth" Value="12"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ScrollBar"><Track x:Name="PART_Track" IsDirectionReversed="True"><Track.DecreaseRepeatButton><RepeatButton Style="{StaticResource Page}" Command="ScrollBar.PageUpCommand"/></Track.DecreaseRepeatButton><Track.Thumb><Thumb Style="{StaticResource Thumb}" MinHeight="28"/></Track.Thumb><Track.IncreaseRepeatButton><RepeatButton Style="{StaticResource Page}" Command="ScrollBar.PageDownCommand"/></Track.IncreaseRepeatButton></Track></ControlTemplate></Setter.Value></Setter>
    <Style.Triggers><Trigger Property="Orientation" Value="Horizontal"><Setter Property="Width" Value="Auto"/><Setter Property="Height" Value="12"/><Setter Property="MinHeight" Value="12"/><Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ScrollBar"><Track x:Name="PART_Track"><Track.DecreaseRepeatButton><RepeatButton Style="{StaticResource Page}" Command="ScrollBar.PageLeftCommand"/></Track.DecreaseRepeatButton><Track.Thumb><Thumb Style="{StaticResource Thumb}" MinWidth="28"/></Track.Thumb><Track.IncreaseRepeatButton><RepeatButton Style="{StaticResource Page}" Command="ScrollBar.PageRightCommand"/></Track.IncreaseRepeatButton></Track></ControlTemplate></Setter.Value></Setter></Trigger></Style.Triggers>
  </Style>
  <Style TargetType="ScrollViewer"><Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ScrollViewer"><Grid><Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions><Grid.RowDefinitions><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions><ScrollContentPresenter CanContentScroll="{TemplateBinding CanContentScroll}" Margin="{TemplateBinding Padding}"/><ScrollBar x:Name="PART_VerticalScrollBar" Grid.Column="1" Value="{TemplateBinding VerticalOffset}" Maximum="{TemplateBinding ScrollableHeight}" ViewportSize="{TemplateBinding ViewportHeight}" Visibility="{TemplateBinding ComputedVerticalScrollBarVisibility}"/><ScrollBar x:Name="PART_HorizontalScrollBar" Grid.Row="1" Orientation="Horizontal" Value="{TemplateBinding HorizontalOffset}" Maximum="{TemplateBinding ScrollableWidth}" ViewportSize="{TemplateBinding ViewportWidth}" Visibility="{TemplateBinding ComputedHorizontalScrollBarVisibility}"/></Grid></ControlTemplate></Setter.Value></Setter></Style>

  <Style TargetType="ProgressBar"><Setter Property="Height" Value="4"/><Setter Property="Foreground" Value="{DynamicResource Accent}"/><Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ProgressBar"><Grid ClipToBounds="True"><Border x:Name="PART_Track" CornerRadius="2" Background="{DynamicResource Pressed}"/><Border x:Name="PART_Indicator" CornerRadius="2" Background="{TemplateBinding Foreground}" HorizontalAlignment="Left"/><Border x:Name="run" Visibility="Collapsed" CornerRadius="2" Background="{TemplateBinding Foreground}" Width="90" HorizontalAlignment="Left"><Border.RenderTransform><TranslateTransform x:Name="tt" X="-90"/></Border.RenderTransform></Border></Grid>
    <ControlTemplate.Triggers><Trigger Property="IsIndeterminate" Value="True"><Setter TargetName="PART_Indicator" Property="Visibility" Value="Collapsed"/><Setter TargetName="run" Property="Visibility" Value="Visible"/><Trigger.EnterActions><BeginStoryboard x:Name="sb"><Storyboard><DoubleAnimation Storyboard.TargetName="tt" Storyboard.TargetProperty="X" From="-90" To="700" Duration="0:0:1.6" RepeatBehavior="Forever"/></Storyboard></BeginStoryboard></Trigger.EnterActions><Trigger.ExitActions><StopStoryboard BeginStoryboardName="sb"/></Trigger.ExitActions></Trigger></ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter></Style>

  <Style TargetType="ToolTip"><Setter Property="Foreground" Value="{DynamicResource Text}"/><Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ToolTip"><Border Background="{DynamicResource Surface}" BorderBrush="{DynamicResource StrokeStrong}" BorderThickness="1" CornerRadius="5" Padding="9,6"><ContentPresenter/></Border></ControlTemplate></Setter.Value></Setter></Style>

  <!-- small status label -->
  <Style x:Key="Pill" TargetType="Border"><Setter Property="CornerRadius" Value="9"/><Setter Property="Padding" Value="8,1"/><Setter Property="Margin" Value="8,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Background" Value="{DynamicResource Pressed}"/>
    <Style.Triggers><DataTrigger Binding="{Binding State}" Value=""><Setter Property="Visibility" Value="Collapsed"/></DataTrigger><DataTrigger Binding="{Binding State}" Value="Started"><Setter Property="Background" Value="{DynamicResource SuccessSoft}"/></DataTrigger></Style.Triggers></Style>
  <Style x:Key="PillText" TargetType="TextBlock"><Setter Property="FontSize" Value="11.5"/><Setter Property="Foreground" Value="{DynamicResource Text2}"/><Style.Triggers><DataTrigger Binding="{Binding State}" Value="Started"><Setter Property="Foreground" Value="{DynamicResource Success}"/></DataTrigger></Style.Triggers></Style>
  <Style x:Key="BadgeText" TargetType="TextBlock"><Setter Property="FontSize" Value="11.5"/><Setter Property="FontWeight" Value="SemiBold"/><Setter Property="Margin" Value="8,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Foreground" Value="{DynamicResource WarnText}"/><Style.Triggers><DataTrigger Binding="{Binding Badge}" Value="Adding"><Setter Property="Foreground" Value="{DynamicResource Success}"/></DataTrigger><DataTrigger Binding="{Binding Badge}" Value="Removing"><Setter Property="Foreground" Value="{DynamicResource DangerText}"/></DataTrigger></Style.Triggers></Style>

  <!-- list rows -->
  <Style x:Key="NodeRow" TargetType="ListBoxItem">
    <Setter Property="Visibility" Value="{Binding IsVisible, Converter={StaticResource B2V}}"/><Setter Property="FocusVisualStyle" Value="{x:Null}"/><Setter Property="Foreground" Value="{DynamicResource Text}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ListBoxItem"><Border x:Name="b" CornerRadius="4" Padding="10,6" Margin="6,1" Background="Transparent"><ContentPresenter/></Border><ControlTemplate.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Background" Value="{DynamicResource Hover}"/></Trigger><Trigger Property="IsSelected" Value="True"><Setter TargetName="b" Property="Background" Value="{DynamicResource AccentSoft}"/></Trigger></ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style TargetType="ListBox"><Setter Property="Background" Value="Transparent"/><Setter Property="BorderThickness" Value="0"/><Setter Property="Padding" Value="0,5"/><Setter Property="ScrollViewer.HorizontalScrollBarVisibility" Value="Disabled"/><Setter Property="VirtualizingStackPanel.IsVirtualizing" Value="True"/><Setter Property="VirtualizingStackPanel.VirtualizationMode" Value="Recycling"/><Setter Property="FocusVisualStyle" Value="{x:Null}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ListBox"><ScrollViewer Focusable="False" Padding="{TemplateBinding Padding}" CanContentScroll="{TemplateBinding ScrollViewer.CanContentScroll}" HorizontalScrollBarVisibility="{TemplateBinding ScrollViewer.HorizontalScrollBarVisibility}" VerticalScrollBarVisibility="Auto"><ItemsPresenter/></ScrollViewer></ControlTemplate></Setter.Value></Setter></Style>
  <DataTemplate x:Key="ListNode"><StackPanel ToolTip="{Binding Name}"><DockPanel><Border DockPanel.Dock="Right" Style="{StaticResource Pill}"><TextBlock Text="{Binding State}" Style="{StaticResource PillText}"/></Border><TextBlock DockPanel.Dock="Right" Text="{Binding Badge}" Style="{StaticResource BadgeText}"/><TextBlock Text="{Binding Name}" TextTrimming="CharacterEllipsis"/></DockPanel>
    <TextBlock Text="{Binding Sub}" FontSize="12" TextTrimming="CharacterEllipsis" Margin="0,1,0,0"><TextBlock.Style><Style TargetType="TextBlock"><Setter Property="Foreground" Value="{DynamicResource Text2}"/><Style.Triggers><DataTrigger Binding="{Binding Sub}" Value=""><Setter Property="Visibility" Value="Collapsed"/></DataTrigger></Style.Triggers></Style></TextBlock.Style></TextBlock></StackPanel></DataTemplate>

  <!-- tree rows -->
  <HierarchicalDataTemplate x:Key="TreeNode" ItemsSource="{Binding Children}">
    <CheckBox IsChecked="{Binding IsChecked}" Focusable="False" HorizontalAlignment="Stretch"><StackPanel Orientation="Horizontal"><TextBlock Text="{Binding Name}"><TextBlock.Style><Style TargetType="TextBlock"><Setter Property="Foreground" Value="{DynamicResource Text}"/><Style.Triggers><DataTrigger Binding="{Binding IsFolder}" Value="True"><Setter Property="FontWeight" Value="SemiBold"/></DataTrigger></Style.Triggers></Style></TextBlock.Style></TextBlock><Border Style="{StaticResource Pill}"><TextBlock Text="{Binding State}" Style="{StaticResource PillText}"/></Border><TextBlock Text="{Binding Badge}" Style="{StaticResource BadgeText}"/><TextBlock Text="{Binding Sub}" Style="{StaticResource Quiet}" FontSize="12" Margin="9,1,0,0"/></StackPanel></CheckBox>
  </HierarchicalDataTemplate>
  <Style TargetType="TreeView"><Setter Property="Background" Value="Transparent"/><Setter Property="BorderThickness" Value="0"/><Setter Property="Padding" Value="6,6"/><Setter Property="VirtualizingStackPanel.IsVirtualizing" Value="True"/><Setter Property="VirtualizingStackPanel.VirtualizationMode" Value="Recycling"/><Setter Property="FocusVisualStyle" Value="{x:Null}"/>
    <Setter Property="ItemsPanel"><Setter.Value><ItemsPanelTemplate><VirtualizingStackPanel/></ItemsPanelTemplate></Setter.Value></Setter>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="TreeView"><ScrollViewer Focusable="False" Padding="{TemplateBinding Padding}" CanContentScroll="True" HorizontalScrollBarVisibility="Auto" VerticalScrollBarVisibility="Auto"><ItemsPresenter/></ScrollViewer></ControlTemplate></Setter.Value></Setter></Style>
  <Style TargetType="TreeViewItem">
    <Setter Property="IsExpanded" Value="{Binding IsExpanded, Mode=TwoWay}"/><Setter Property="Visibility" Value="{Binding IsVisible, Converter={StaticResource B2V}}"/><Setter Property="FocusVisualStyle" Value="{x:Null}"/>
    <Setter Property="ItemsPanel"><Setter.Value><ItemsPanelTemplate><VirtualizingStackPanel/></ItemsPanelTemplate></Setter.Value></Setter>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="TreeViewItem"><StackPanel><Border x:Name="b" CornerRadius="4" Background="Transparent" Padding="4,4,8,4"><DockPanel><ToggleButton x:Name="ex" DockPanel.Dock="Left" Width="18" Focusable="False" IsChecked="{Binding IsExpanded, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}"><ToggleButton.Template><ControlTemplate TargetType="ToggleButton"><Border Background="Transparent" Cursor="Hand"><Path x:Name="p" Data="M0 0 L4 4 L0 8" Stroke="{DynamicResource Text2}" StrokeThickness="1.4" HorizontalAlignment="Center" VerticalAlignment="Center" RenderTransformOrigin="0.5,0.5"/></Border><ControlTemplate.Triggers><Trigger Property="IsChecked" Value="True"><Setter TargetName="p" Property="RenderTransform"><Setter.Value><RotateTransform Angle="90"/></Setter.Value></Setter></Trigger></ControlTemplate.Triggers></ControlTemplate></ToggleButton.Template></ToggleButton><ContentPresenter x:Name="PART_Header" ContentSource="Header"/></DockPanel></Border><ItemsPresenter x:Name="kids" Margin="20,0,0,0"/></StackPanel>
      <ControlTemplate.Triggers><Trigger Property="HasItems" Value="False"><Setter TargetName="ex" Property="Visibility" Value="Hidden"/></Trigger><Trigger Property="IsExpanded" Value="False"><Setter TargetName="kids" Property="Visibility" Value="Collapsed"/></Trigger><Trigger SourceName="b" Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Background" Value="{DynamicResource Hover}"/></Trigger><MultiTrigger><MultiTrigger.Conditions><Condition Property="IsSelected" Value="True"/><Condition Property="IsSelectionActive" Value="True"/></MultiTrigger.Conditions><Setter TargetName="b" Property="Background" Value="{DynamicResource AccentSoft}"/></MultiTrigger></ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
  </Style>

  <!-- diff rows and log rows -->
  <Style x:Key="PlainRow" TargetType="ListBoxItem"><Setter Property="FocusVisualStyle" Value="{x:Null}"/><Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ListBoxItem"><ContentPresenter/></ControlTemplate></Setter.Value></Setter></Style>
  <DataTemplate x:Key="DiffRow"><Border x:Name="r" Padding="0,1"><Grid><Grid.ColumnDefinitions><ColumnDefinition Width="46"/><ColumnDefinition Width="46"/><ColumnDefinition Width="22"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions><TextBlock Text="{Binding OldNo}" Foreground="{DynamicResource Text3}" TextAlignment="Right"/><TextBlock Grid.Column="1" Text="{Binding NewNo}" Foreground="{DynamicResource Text3}" TextAlignment="Right"/><TextBlock Grid.Column="2" Text="{Binding Sign}" TextAlignment="Center"/><TextBlock x:Name="t" Grid.Column="3" Text="{Binding Text}" Margin="0,0,16,0"/></Grid></Border>
    <DataTemplate.Triggers><DataTrigger Binding="{Binding Kind}" Value="Add"><Setter TargetName="r" Property="Background" Value="{DynamicResource AddBg}"/></DataTrigger><DataTrigger Binding="{Binding Kind}" Value="Del"><Setter TargetName="r" Property="Background" Value="{DynamicResource DelBg}"/></DataTrigger><DataTrigger Binding="{Binding Kind}" Value="Skip"><Setter TargetName="r" Property="Background" Value="{DynamicResource Hover}"/><Setter TargetName="t" Property="Foreground" Value="{DynamicResource Text2}"/></DataTrigger></DataTemplate.Triggers></DataTemplate>
  <DataTemplate x:Key="FileRow"><StackPanel ToolTip="{Binding Path}"><DockPanel><TextBlock DockPanel.Dock="Right" Text="{Binding Stat}" Style="{StaticResource Quiet}" FontSize="12" Margin="8,0,0,0" VerticalAlignment="Center"/><TextBlock Text="{Binding FileName}" TextTrimming="CharacterEllipsis"/></DockPanel><TextBlock FontSize="12" Text="{Binding KindLabel}"><TextBlock.Style><Style TargetType="TextBlock"><Setter Property="Foreground" Value="{DynamicResource Text2}"/><Style.Triggers><DataTrigger Binding="{Binding Kind}" Value="add"><Setter Property="Foreground" Value="{DynamicResource Success}"/></DataTrigger><DataTrigger Binding="{Binding Kind}" Value="delete"><Setter Property="Foreground" Value="{DynamicResource DangerText}"/></DataTrigger></Style.Triggers></Style></TextBlock.Style></TextBlock></StackPanel></DataTemplate>
  <Style x:Key="FileItem" TargetType="ListBoxItem"><Setter Property="FocusVisualStyle" Value="{x:Null}"/><Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ListBoxItem"><Border x:Name="b" CornerRadius="4" Padding="10,6" Margin="6,1" Background="Transparent"><ContentPresenter/></Border><ControlTemplate.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Background" Value="{DynamicResource Hover}"/></Trigger><Trigger Property="IsSelected" Value="True"><Setter TargetName="b" Property="Background" Value="{DynamicResource AccentSoft}"/></Trigger></ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter></Style>
  <DataTemplate x:Key="LogRow"><Grid><Grid.ColumnDefinitions><ColumnDefinition Width="72"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions><TextBlock Text="{Binding Time}" Foreground="{DynamicResource Text3}"/><TextBlock x:Name="t" Grid.Column="1" Text="{Binding Text}" TextWrapping="Wrap"/></Grid><DataTemplate.Triggers><DataTrigger Binding="{Binding Level}" Value="ERROR"><Setter TargetName="t" Property="Foreground" Value="{DynamicResource DangerText}"/></DataTrigger><DataTrigger Binding="{Binding Level}" Value="WARN"><Setter TargetName="t" Property="Foreground" Value="{DynamicResource WarnText}"/></DataTrigger><DataTrigger Binding="{Binding Level}" Value="SUCCESS"><Setter TargetName="t" Property="Foreground" Value="{DynamicResource Success}"/></DataTrigger><DataTrigger Binding="{Binding Level}" Value="DEBUG"><Setter TargetName="t" Property="Foreground" Value="{DynamicResource Text2}"/></DataTrigger></DataTemplate.Triggers></DataTemplate>
  <DataTemplate x:Key="HistRow"><Grid><Grid.ColumnDefinitions><ColumnDefinition Width="150"/><ColumnDefinition Width="70"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions><TextBlock Text="{Binding When}"/><TextBlock Grid.Column="1" Text="{Binding Action}" FontWeight="SemiBold"/><StackPanel Grid.Column="2"><TextBlock Text="{Binding Counts}"/><TextBlock Text="{Binding Names}" Style="{StaticResource Quiet}" FontSize="12" TextTrimming="CharacterEllipsis"/></StackPanel></Grid></DataTemplate>
</Window.Resources>
'@

# ---- pages ----
$pgConnect = @"
<ScrollViewer x:Name="PgConnect" VerticalScrollBarVisibility="Auto" Visibility="Collapsed"><StackPanel MaxWidth="860" HorizontalAlignment="Left" Width="{Binding ViewportWidth, RelativeSource={RelativeSource AncestorType=ScrollViewer}}">
  $(Get-PageHead 'Connect' 'Sign in, pick the repository your data factory saves to, then load it.')
  <Border Style="{StaticResource Card}"><Grid><Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
    <StackPanel VerticalAlignment="Center"><TextBlock x:Name="AcctTitle" Text="Not signed in" Style="{StaticResource H2}"/><TextBlock x:Name="AcctSub" Text="Uses the Windows sign-in box, so no browser tab opens." Style="{StaticResource Quiet}" TextWrapping="Wrap" Margin="0,3,16,0"/></StackPanel>
    <StackPanel Grid.Column="1" Orientation="Horizontal"><Button x:Name="BtnBrowser" Style="{StaticResource Subtle}" Content="Use the browser instead" Margin="0,0,6,0"/><Button x:Name="BtnSignIn" Style="{StaticResource Primary}" Content="Sign in"/></StackPanel></Grid></Border>
  <Border Style="{StaticResource Card}" Margin="0,12,0,0"><StackPanel>
    <TextBlock Text="Repository" Style="{StaticResource H2}" Margin="0,0,0,12"/>
    <Grid><Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="16"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions><Grid.RowDefinitions><RowDefinition/><RowDefinition/></Grid.RowDefinitions>
      <StackPanel><TextBlock Text="Organization" Style="{StaticResource Lbl}"/><ComboBox x:Name="CmbOrg" IsEditable="True" IsEnabled="False" AutomationProperties.Name="Organization"/></StackPanel>
      <StackPanel Grid.Column="2"><TextBlock Text="Project" Style="{StaticResource Lbl}"/><ComboBox x:Name="CmbProject" IsEnabled="False" AutomationProperties.Name="Project"/></StackPanel>
      <StackPanel Grid.Row="1" Margin="0,12,0,0"><TextBlock Text="Repository" Style="{StaticResource Lbl}"/><ComboBox x:Name="CmbRepo" IsEnabled="False" AutomationProperties.Name="Repository"/></StackPanel>
      <StackPanel Grid.Row="1" Grid.Column="2" Margin="0,12,0,0"><TextBlock Text="Branch" Style="{StaticResource Lbl}"/><ComboBox x:Name="CmbBranch" IsEnabled="False" AutomationProperties.Name="Branch"/></StackPanel></Grid>
    <TextBlock x:Name="BranchNote" Text="Changes are committed straight to this branch, with no pull request." Style="{StaticResource Quiet}" Margin="0,12,0,0"/></StackPanel></Border>
  <Border Style="{StaticResource Card}" Margin="0,12,0,0"><StackPanel>
    <DockPanel><StackPanel DockPanel.Dock="Right" Orientation="Horizontal"><Button x:Name="BtnClearCache" Style="{StaticResource Subtle}" Content="Clear cache" Margin="0,0,6,0" ToolTip="Deletes the saved copies on this PC. The next load downloads every file again."/><Button x:Name="BtnLoad" Style="{StaticResource Primary}" Content="Load resources" IsEnabled="False"/></StackPanel>
      <StackPanel VerticalAlignment="Center"><TextBlock Text="Data factory resources" Style="{StaticResource H2}"/><TextBlock x:Name="LoadSub" Text="Nothing loaded yet." Style="{StaticResource Quiet}" TextWrapping="Wrap" Margin="0,3,16,0"/></StackPanel></DockPanel>
    <ProgressBar x:Name="LoadBar" Margin="0,16,0,0" Visibility="Collapsed"/>
    <UniformGrid x:Name="Tiles" Rows="1" Margin="0,18,0,0" Visibility="Collapsed">
      <StackPanel><TextBlock x:Name="NTrig" FontSize="22" FontWeight="SemiBold"/><TextBlock Text="Triggers" Style="{StaticResource Quiet}"/></StackPanel><StackPanel><TextBlock x:Name="NPipe" FontSize="22" FontWeight="SemiBold"/><TextBlock Text="Pipelines" Style="{StaticResource Quiet}"/></StackPanel><StackPanel><TextBlock x:Name="NDs" FontSize="22" FontWeight="SemiBold"/><TextBlock Text="Datasets" Style="{StaticResource Quiet}"/></StackPanel><StackPanel><TextBlock x:Name="NLs" FontSize="22" FontWeight="SemiBold"/><TextBlock Text="Linked services" Style="{StaticResource Quiet}"/></StackPanel><StackPanel><TextBlock x:Name="NDf" FontSize="22" FontWeight="SemiBold"/><TextBlock Text="Data flows" Style="{StaticResource Quiet}"/></StackPanel><StackPanel><TextBlock x:Name="NIr" FontSize="22" FontWeight="SemiBold"/><TextBlock Text="Runtimes" Style="{StaticResource Quiet}"/></StackPanel></UniformGrid>
    <Border x:Name="BadFiles" Background="{DynamicResource WarnSoft}" CornerRadius="6" Padding="12,9" Margin="0,16,0,0" Visibility="Collapsed"><TextBlock x:Name="BadFilesText" TextWrapping="Wrap"/></Border></StackPanel></Border>
</StackPanel></ScrollViewer>
"@

$pgEdit = Get-PageXaml 'Edit' 'Edit a trigger' 'Add or remove pipelines on one trigger. Double-click a pipeline to move it.' @"
<Grid.ColumnDefinitions><ColumnDefinition Width="300"/><ColumnDefinition Width="12"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
$(Get-PickerXaml 'EdTrig' 'Triggers' 'Filter triggers' -Single)
<Grid Grid.Column="2"><Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="12"/><RowDefinition Height="*"/></Grid.RowDefinitions>
  <Border Style="{StaticResource Card}" Padding="16,12"><DockPanel><Border x:Name="EdPill" DockPanel.Dock="Right" Style="{StaticResource Pill}"><TextBlock x:Name="EdState" Style="{StaticResource PillText}"/></Border><StackPanel><TextBlock x:Name="EdName" Text="Pick a trigger" Style="{StaticResource H2}" TextTrimming="CharacterEllipsis"/><TextBlock x:Name="EdInfo" Text="Its pipelines show below." Style="{StaticResource Quiet}" TextTrimming="CharacterEllipsis" Margin="0,2,0,0"/></StackPanel></DockPanel></Border>
  <Grid Grid.Row="2"><Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="56"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
    $(Get-PickerXaml 'EdOn' 'On this trigger' 'Filter' -Single)
    <StackPanel Grid.Column="1" VerticalAlignment="Center"><Button x:Name="BtnAddPl" Padding="0" Width="36" ToolTip="Add the selected pipelines to the trigger" AutomationProperties.Name="Add to trigger"><Path Style="{StaticResource Ico}" Data="{StaticResource GLeft}"/></Button><Button x:Name="BtnRemPl" Padding="0" Width="36" Margin="0,8,0,0" ToolTip="Remove the selected pipelines from the trigger" AutomationProperties.Name="Remove from trigger"><Path Style="{StaticResource Ico}" Data="{StaticResource GRight}"/></Button></StackPanel>
    $(Get-PickerXaml 'EdOff' 'Available' 'Filter' -Single -Attr 'Grid.Column="2"')</Grid></Grid>
"@ '<Button x:Name="BtnEdit" DockPanel.Dock="Right" Style="{StaticResource Primary}" Content="Review changes"/><Button x:Name="BtnDelTrig" DockPanel.Dock="Right" Style="{StaticResource DangerLine}" Content="Delete trigger" Margin="0,0,8,0" ToolTipService.ShowOnDisabled="True" ToolTip="Available once no pipelines are left on the trigger"/><TextBlock x:Name="EditNote" Style="{StaticResource Quiet}" VerticalAlignment="Center" TextTrimming="CharacterEllipsis"/>'

$pgCreate = Get-PageXaml 'Create' 'Create a trigger' 'Build a new trigger, or open an existing one and change its settings.' @"
<Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="12"/><ColumnDefinition Width="400"/></Grid.ColumnDefinitions>
<Border Style="{StaticResource Card}" Padding="0"><ScrollViewer VerticalScrollBarVisibility="Auto" Padding="18,16"><StackPanel>
  <Grid><Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="16"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
    <StackPanel><TextBlock Text="Start from" Style="{StaticResource Lbl}"/><ComboBox x:Name="CrLoad" AutomationProperties.Name="Start from"/></StackPanel><StackPanel Grid.Column="2"><TextBlock Text="Trigger name" Style="{StaticResource Lbl}"/><TextBox x:Name="CrName" AutomationProperties.Name="Trigger name"/></StackPanel></Grid>
  <TextBlock Text="Type" Style="{StaticResource Lbl}" Margin="0,16,0,5"/>
  <Border Style="{StaticResource SegBox}"><StackPanel Orientation="Horizontal"><RadioButton x:Name="CrSched" Style="{StaticResource Seg}" GroupName="CrType" Content="Schedule" IsChecked="True"/><RadioButton x:Name="CrTumb" Style="{StaticResource Seg}" GroupName="CrType" Content="Tumbling window"/><RadioButton x:Name="CrBlob" Style="{StaticResource Seg}" GroupName="CrType" Content="Storage event"/></StackPanel></Border>
  <StackPanel x:Name="PnSched" Margin="0,16,0,0">
    <Grid><Grid.ColumnDefinitions><ColumnDefinition Width="90"/><ColumnDefinition Width="10"/><ColumnDefinition Width="130"/><ColumnDefinition Width="16"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions><StackPanel><TextBlock Text="Every" Style="{StaticResource Lbl}"/><TextBox x:Name="ScInt" Text="1" AutomationProperties.Name="Interval"/></StackPanel><StackPanel Grid.Column="2"><TextBlock Text=" " Style="{StaticResource Lbl}"/><ComboBox x:Name="ScFreq" AutomationProperties.Name="Frequency"/></StackPanel><StackPanel Grid.Column="4"><TextBlock Text="Time zone" Style="{StaticResource Lbl}"/><ComboBox x:Name="ScTz" AutomationProperties.Name="Time zone"/></StackPanel></Grid>
    <Grid Margin="0,14,0,0"><Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="16"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions><StackPanel><TextBlock Text="Starts" Style="{StaticResource Lbl}"/><TextBox x:Name="ScStart" Tag="yyyy-MM-dd HH:mm:ss" AutomationProperties.Name="Start time"/></StackPanel><StackPanel Grid.Column="2"><TextBlock Text="Ends (blank for never)" Style="{StaticResource Lbl}"/><TextBox x:Name="ScEnd" Tag="yyyy-MM-dd HH:mm:ss" AutomationProperties.Name="End time"/></StackPanel></Grid>
    <StackPanel x:Name="PnDays" Margin="0,14,0,0"><TextBlock Text="On these days" Style="{StaticResource Lbl}"/><WrapPanel><CheckBox x:Name="DMonday" Content="Mon" Margin="0,2,16,2"/><CheckBox x:Name="DTuesday" Content="Tue" Margin="0,2,16,2"/><CheckBox x:Name="DWednesday" Content="Wed" Margin="0,2,16,2"/><CheckBox x:Name="DThursday" Content="Thu" Margin="0,2,16,2"/><CheckBox x:Name="DFriday" Content="Fri" Margin="0,2,16,2"/><CheckBox x:Name="DSaturday" Content="Sat" Margin="0,2,16,2"/><CheckBox x:Name="DSunday" Content="Sun" Margin="0,2,16,2"/></WrapPanel></StackPanel>
    <Grid x:Name="PnTimes" Margin="0,14,0,0"><Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="16"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions><StackPanel><TextBlock Text="At these hours (optional)" Style="{StaticResource Lbl}"/><TextBox x:Name="ScHours" Tag="for example 6, 18" AutomationProperties.Name="Hours"/></StackPanel><StackPanel Grid.Column="2"><TextBlock Text="At these minutes (optional)" Style="{StaticResource Lbl}"/><TextBox x:Name="ScMins" Tag="for example 0, 30" AutomationProperties.Name="Minutes"/></StackPanel></Grid>
  </StackPanel>
  <StackPanel x:Name="PnTumb" Margin="0,16,0,0" Visibility="Collapsed">
    <Grid><Grid.ColumnDefinitions><ColumnDefinition Width="90"/><ColumnDefinition Width="10"/><ColumnDefinition Width="130"/><ColumnDefinition Width="16"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions><StackPanel><TextBlock Text="Every" Style="{StaticResource Lbl}"/><TextBox x:Name="TwInt" Text="1" AutomationProperties.Name="Window size"/></StackPanel><StackPanel Grid.Column="2"><TextBlock Text=" " Style="{StaticResource Lbl}"/><ComboBox x:Name="TwFreq" AutomationProperties.Name="Window unit"/></StackPanel><StackPanel Grid.Column="4"><TextBlock Text="Starts (UTC)" Style="{StaticResource Lbl}"/><TextBox x:Name="TwStart" Tag="yyyy-MM-dd HH:mm:ss" AutomationProperties.Name="Start time in UTC"/></StackPanel></Grid>
    <Grid Margin="0,14,0,0"><Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="12"/><ColumnDefinition Width="*"/><ColumnDefinition Width="12"/><ColumnDefinition Width="*"/><ColumnDefinition Width="12"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions><StackPanel><TextBlock Text="Delay (hh:mm:ss)" Style="{StaticResource Lbl}"/><TextBox x:Name="TwDelay" Text="00:00:00" AutomationProperties.Name="Delay"/></StackPanel><StackPanel Grid.Column="2"><TextBlock Text="Max at once" Style="{StaticResource Lbl}"/><TextBox x:Name="TwConc" Text="1" AutomationProperties.Name="Max concurrency"/></StackPanel><StackPanel Grid.Column="4"><TextBlock Text="Retries" Style="{StaticResource Lbl}"/><TextBox x:Name="TwRetry" Text="0" AutomationProperties.Name="Retry count"/></StackPanel><StackPanel Grid.Column="6"><TextBlock Text="Retry wait (sec)" Style="{StaticResource Lbl}"/><TextBox x:Name="TwWait" Text="30" AutomationProperties.Name="Retry interval"/></StackPanel></Grid>
  </StackPanel>
  <StackPanel x:Name="PnBlob" Margin="0,16,0,0" Visibility="Collapsed">
    <TextBlock Text="Storage account resource ID" Style="{StaticResource Lbl}"/><TextBox x:Name="BlScope" Tag="/subscriptions/.../storageAccounts/name" AutomationProperties.Name="Storage account resource ID"/>
    <Grid Margin="0,14,0,0"><Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="16"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions><StackPanel><TextBlock Text="Path begins with" Style="{StaticResource Lbl}"/><TextBox x:Name="BlBegin" Tag="/container/blobs/folder/" AutomationProperties.Name="Path begins with"/></StackPanel><StackPanel Grid.Column="2"><TextBlock Text="Path ends with" Style="{StaticResource Lbl}"/><TextBox x:Name="BlEnd" Tag=".csv" AutomationProperties.Name="Path ends with"/></StackPanel></Grid>
    <WrapPanel Margin="0,14,0,0"><CheckBox x:Name="BlMade" Content="When a blob is created" IsChecked="True" Margin="0,2,20,2"/><CheckBox x:Name="BlGone" Content="When a blob is deleted" Margin="0,2,20,2"/><CheckBox x:Name="BlEmpty" Content="Ignore empty blobs" IsChecked="True" Margin="0,2"/></WrapPanel>
  </StackPanel>
  <CheckBox x:Name="CrStart" Content="Start it when the factory is published" Margin="0,18,0,0" HorizontalAlignment="Left"/>
</StackPanel></ScrollViewer></Border>
$(Get-PickerXaml 'Cr' 'Runs these pipelines' -Attr 'Grid.Column="2"')
"@ '<Button x:Name="BtnCreate" DockPanel.Dock="Right" Style="{StaticResource Primary}" Content="Review changes"/><TextBlock x:Name="CreateNote" Style="{StaticResource Quiet}" VerticalAlignment="Center" TextTrimming="CharacterEllipsis"/>'

$pgClone = Get-PageXaml 'Clone' 'Bulk clone' 'Copy one trigger once per pipeline. Each copy is named after its pipeline plus 8 random characters.' @"
<Grid.ColumnDefinitions><ColumnDefinition Width="300"/><ColumnDefinition Width="12"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
$(Get-PickerXaml 'ClTrig' 'Copy this trigger' 'Filter triggers' -Single)
<Grid Grid.Column="2"><Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="12"/><RowDefinition Height="*"/></Grid.RowDefinitions>
  <Border Style="{StaticResource Card}" Padding="16,14"><StackPanel><TextBlock x:Name="ClName" Text="Pick a trigger to copy" Style="{StaticResource H2}" TextTrimming="CharacterEllipsis"/><TextBlock x:Name="ClInfo" Text=" " Style="{StaticResource Quiet}" TextTrimming="CharacterEllipsis" Margin="0,2,0,12"/>
    <WrapPanel><StackPanel x:Name="PnClStart" Orientation="Horizontal" Margin="0,0,24,6"><TextBlock Text="Start time" Style="{StaticResource Quiet}" VerticalAlignment="Center" Margin="0,0,8,0"/><ComboBox x:Name="ClWhen" Width="160" AutomationProperties.Name="Start time choice"/><TextBox x:Name="ClStart" Width="160" Margin="8,0,0,0" Visibility="Collapsed" Tag="yyyy-MM-dd HH:mm:ss" AutomationProperties.Name="Start time, your local time"/><TextBlock x:Name="ClUtc" Style="{StaticResource Quiet}" VerticalAlignment="Center" Margin="10,0,0,0"/></StackPanel>
      <CheckBox x:Name="ClRun" Content="Start the copies on publish" IsChecked="True" Margin="0,0,24,6"/><CheckBox x:Name="ClStrip" Content="Remove these pipelines from the original" Margin="0,0,0,6"/></WrapPanel></StackPanel></Border>
  $(Get-PickerXaml 'Cl' 'Make a copy for each of these pipelines' -Attr 'Grid.Row="2"')</Grid>
"@ '<Button x:Name="BtnClone" DockPanel.Dock="Right" Style="{StaticResource Primary}" Content="Review changes"/><TextBlock x:Name="CloneNote" Style="{StaticResource Quiet}" VerticalAlignment="Center" TextTrimming="CharacterEllipsis"/>'

$pgMass = Get-PageXaml 'Mass' 'Start or stop triggers' 'Pick pipelines and every trigger that runs them is started or stopped. ADF applies it the next time you publish.' @"
<Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="12"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
$(Get-PickerXaml 'Ms' 'Pipelines')
<Grid Grid.Column="2"><Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="12"/><RowDefinition Height="*"/></Grid.RowDefinitions>
  <Border Style="{StaticResource Card}" Padding="16,12"><DockPanel><Button x:Name="BtnHistory" DockPanel.Dock="Right" Style="{StaticResource Subtle}" Content="History"/><Border Style="{StaticResource SegBox}"><StackPanel Orientation="Horizontal"><RadioButton x:Name="MsStart" Style="{StaticResource Seg}" GroupName="MsAct" Content="Start"/><RadioButton x:Name="MsStop" Style="{StaticResource Seg}" GroupName="MsAct" Content="Stop"/></StackPanel></Border></DockPanel></Border>
  $(Get-PickerXaml 'MsHit' 'Triggers that will change' 'Filter' -Single -Attr 'Grid.Row="2"')</Grid>
"@ '<Button x:Name="BtnMass" DockPanel.Dock="Right" Style="{StaticResource Primary}" Content="Review changes"/><TextBlock x:Name="MassNote" Style="{StaticResource Quiet}" VerticalAlignment="Center" TextTrimming="CharacterEllipsis"/>'

function Get-MigXaml { param($Id, $Title, $Text, $From, $To, $List)
    Get-PageXaml $Id $Title $Text @"
<Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="12"/><RowDefinition Height="*"/></Grid.RowDefinitions>
<Border Style="{StaticResource Card}"><Grid><Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="44"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions><StackPanel><TextBlock Text="$From" Style="{StaticResource Lbl}"/><ComboBox x:Name="${Id}From" AutomationProperties.Name="$From"/></StackPanel><Path Grid.Column="1" Style="{StaticResource Ico}" Data="{StaticResource GRight}" HorizontalAlignment="Center" VerticalAlignment="Bottom" Margin="0,0,0,8"/><StackPanel Grid.Column="2"><TextBlock Text="$To" Style="{StaticResource Lbl}"/><ComboBox x:Name="${Id}To" AutomationProperties.Name="$To"/></StackPanel></Grid></Border>
$(Get-PickerXaml $Id $List 'Filter by name' -Attr 'Grid.Row="2"')
"@ "<Button x:Name=`"Btn$Id`" DockPanel.Dock=`"Right`" Style=`"{StaticResource Primary}`" Content=`"Review changes`"/><TextBlock x:Name=`"${Id}Note`" Style=`"{StaticResource Quiet}`" VerticalAlignment=`"Center`" TextTrimming=`"CharacterEllipsis`"/>" }
$pgMigDs = Get-MigXaml 'MigDs' 'Move datasets' 'Point datasets at a different linked service.' 'From linked service' 'To linked service' 'Datasets'
$pgMigIr = Get-MigXaml 'MigIr' 'Move linked services' 'Point linked services at a different integration runtime.' 'From integration runtime' 'To integration runtime' 'Linked services'

$exp = foreach ($x in @(@('ExPl', 'Pipelines'), @('ExTr', 'Triggers'), @('ExDs', 'Datasets'), @('ExLs', 'Linked services'), @('ExDf', 'Data flows'))) { Get-PickerXaml $x[0] $x[1] 'Filter by name or folder' -Attr "x:Name=`"$($x[0])Card`" Grid.Row=`"2`"" }
$pgExport = Get-PageXaml 'Export' 'Export files' 'Save the loaded JSON files to a folder on this PC. Nothing in Git changes.' @"
<Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="12"/><RowDefinition Height="*"/></Grid.RowDefinitions>
<Border Style="{StaticResource SegBox}"><StackPanel Orientation="Horizontal"><RadioButton x:Name="ExTabPl" Style="{StaticResource Seg}" GroupName="ExTab" Content="Pipelines" IsChecked="True"/><RadioButton x:Name="ExTabTr" Style="{StaticResource Seg}" GroupName="ExTab" Content="Triggers"/><RadioButton x:Name="ExTabDs" Style="{StaticResource Seg}" GroupName="ExTab" Content="Datasets"/><RadioButton x:Name="ExTabLs" Style="{StaticResource Seg}" GroupName="ExTab" Content="Linked services"/><RadioButton x:Name="ExTabDf" Style="{StaticResource Seg}" GroupName="ExTab" Content="Data flows"/></StackPanel></Border>
$($exp -join "`n")
"@ '<Button x:Name="BtnExport" DockPanel.Dock="Right" Style="{StaticResource Primary}" Content="Export"/><Button x:Name="BtnBrowse" DockPanel.Dock="Right" Content="Browse" Margin="0,0,8,0"/><CheckBox x:Name="ExDeps" DockPanel.Dock="Left" Content="Include everything they use" Margin="0,0,16,0" ToolTip="Adds the datasets, linked services, data flows and child pipelines that your selection refers to"/><TextBox x:Name="ExDir" Tag="Folder to save to" Margin="0,0,8,0" AutomationProperties.Name="Export folder"/>'

$pgOrphan = Get-PageXaml 'Orphan' 'Clean up orphans' 'Triggers that run nothing, and datasets and linked services that nothing in this factory refers to.' @"
<Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
<Border x:Name="OrWarn" Background="{DynamicResource WarnSoft}" CornerRadius="6" Padding="12,9" Margin="0,0,0,12" Visibility="Collapsed"><TextBlock x:Name="OrWarnText" TextWrapping="Wrap"/></Border>
$(Get-PickerXaml 'Or' 'Not used anywhere' 'Filter by name' -Attr 'Grid.Row="1"')
"@ '<Button x:Name="BtnOrphan" DockPanel.Dock="Right" Style="{StaticResource DangerBtn}" Content="Review deletions"/><TextBlock x:Name="OrNote" Style="{StaticResource Quiet}" VerticalAlignment="Center" TextTrimming="CharacterEllipsis"/>'

$pgAnnot = Get-PageXaml 'Annot' 'Annotations' 'Set the annotations (tags) ADF shows for pipelines and triggers.' @"
<Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="12"/><ColumnDefinition Width="*"/><ColumnDefinition Width="12"/><ColumnDefinition Width="280"/></Grid.ColumnDefinitions>
$(Get-PickerXaml 'AnPl' 'Pipelines')
$(Get-PickerXaml 'AnTr' 'Triggers' 'Filter by name' -Attr 'Grid.Column="2"')
<Border Grid.Column="4" Style="{StaticResource Card}"><Grid><Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
  <Border Style="{StaticResource SegBox}"><StackPanel Orientation="Horizontal"><RadioButton x:Name="AnAdd" Style="{StaticResource Seg}" GroupName="AnMode" Content="Add" IsChecked="True"/><RadioButton x:Name="AnDel" Style="{StaticResource Seg}" GroupName="AnMode" Content="Remove"/><RadioButton x:Name="AnSet" Style="{StaticResource Seg}" GroupName="AnMode" Content="Replace"/></StackPanel></Border>
  <TextBlock Grid.Row="1" Text="Annotations, one per line" Style="{StaticResource Lbl}" Margin="0,14,0,5"/><TextBox x:Name="AnText" Grid.Row="2" AcceptsReturn="True" VerticalContentAlignment="Top" VerticalScrollBarVisibility="Auto" AutomationProperties.Name="Annotations"/>
  <TextBlock x:Name="AnHint" Grid.Row="3" Style="{StaticResource Quiet}" TextWrapping="Wrap" Margin="0,10,0,0"/></Grid></Border>
"@ '<Button x:Name="BtnAnnot" DockPanel.Dock="Right" Style="{StaticResource Primary}" Content="Review changes"/><TextBlock x:Name="AnNote" Style="{StaticResource Quiet}" VerticalAlignment="Center" TextTrimming="CharacterEllipsis"/>'

$pgConc = Get-PageXaml 'Conc' 'Concurrency and timeouts' 'Limit how many runs overlap, and how long each activity may run.' @"
<Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="12"/><ColumnDefinition Width="380"/></Grid.ColumnDefinitions>
$(Get-PickerXaml 'Co' 'Pipelines')
<StackPanel Grid.Column="2"><Border Style="{StaticResource Card}"><StackPanel><CheckBox x:Name="CoDoConc" Content="Set concurrency" FontWeight="SemiBold" HorizontalAlignment="Left"/><TextBlock Text="The most runs of a pipeline at the same time (1 to 50)." Style="{StaticResource Quiet}" TextWrapping="Wrap" Margin="24,4,0,8"/><TextBox x:Name="CoConc" Text="1" Width="80" HorizontalAlignment="Left" Margin="24,0,0,0" IsEnabled="False" AutomationProperties.Name="Concurrency"/></StackPanel></Border>
  <Border Style="{StaticResource Card}" Margin="0,12,0,0"><StackPanel><CheckBox x:Name="CoDoTime" Content="Set activity timeout" FontWeight="SemiBold" HorizontalAlignment="Left"/><TextBlock Text="Written to every activity that has a policy, including nested ones. ADF allows 10 minutes to 7 days." Style="{StaticResource Quiet}" TextWrapping="Wrap" Margin="24,4,0,8"/><StackPanel Orientation="Horizontal" Margin="24,0,0,0"><TextBox x:Name="CoDays" Text="0" Width="52" IsEnabled="False" AutomationProperties.Name="Days"/><TextBlock Text="days" Style="{StaticResource Quiet}" VerticalAlignment="Center" Margin="6,0,14,0"/><TextBox x:Name="CoHours" Text="2" Width="52" IsEnabled="False" AutomationProperties.Name="Hours"/><TextBlock Text="hours" Style="{StaticResource Quiet}" VerticalAlignment="Center" Margin="6,0,14,0"/><TextBox x:Name="CoMins" Text="0" Width="52" IsEnabled="False" AutomationProperties.Name="Minutes"/><TextBlock Text="min" Style="{StaticResource Quiet}" VerticalAlignment="Center" Margin="6,0,0,0"/></StackPanel></StackPanel></Border></StackPanel>
"@ '<Button x:Name="BtnConc" DockPanel.Dock="Right" Style="{StaticResource Primary}" Content="Review changes"/><TextBlock x:Name="CoNote" Style="{StaticResource Quiet}" VerticalAlignment="Center" TextTrimming="CharacterEllipsis"/>'

$nav = @'
<DockPanel LastChildFill="True">
  <StackPanel DockPanel.Dock="Bottom" Margin="0,8,0,0"><Border Height="1" Background="{DynamicResource Stroke}" Margin="6,0,6,8"/><Button x:Name="BtnTheme" Style="{StaticResource Subtle}" HorizontalAlignment="Stretch" HorizontalContentAlignment="Left"><StackPanel Orientation="Horizontal" Margin="5,0,0,0"><Path Style="{StaticResource Ico}" Data="{StaticResource GTheme}"/><TextBlock x:Name="ThemeText" Text="Dark theme" Margin="11,0,0,0"/></StackPanel></Button></StackPanel>
  <ScrollViewer VerticalScrollBarVisibility="Auto" Focusable="False"><StackPanel x:Name="NavBox">
    <RadioButton x:Name="NavConnect" Style="{StaticResource Nav}" Tag="{StaticResource GLink}" Content="Connect"/>
    <TextBlock Text="Triggers" Style="{StaticResource NavHead}"/>
    <RadioButton x:Name="NavEdit" Style="{StaticResource Nav}" Tag="{StaticResource GEdit}" Content="Edit a trigger"/>
    <RadioButton x:Name="NavCreate" Style="{StaticResource Nav}" Tag="{StaticResource GPlus}" Content="Create"/>
    <RadioButton x:Name="NavClone" Style="{StaticResource Nav}" Tag="{StaticResource GCopy}" Content="Bulk clone"/>
    <RadioButton x:Name="NavMass" Style="{StaticResource Nav}" Tag="{StaticResource GPower}" Content="Start or stop"/>
    <TextBlock Text="Migrate" Style="{StaticResource NavHead}"/>
    <RadioButton x:Name="NavMigDs" Style="{StaticResource Nav}" Tag="{StaticResource GDb}" Content="Data source"/>
    <RadioButton x:Name="NavMigIr" Style="{StaticResource Nav}" Tag="{StaticResource GServer}" Content="Integration runtime"/>
    <TextBlock Text="Maintain" Style="{StaticResource NavHead}"/>
    <RadioButton x:Name="NavExport" Style="{StaticResource Nav}" Tag="{StaticResource GExport}" Content="Export"/>
    <RadioButton x:Name="NavAnnot" Style="{StaticResource Nav}" Tag="{StaticResource GTag}" Content="Annotations"/>
    <RadioButton x:Name="NavConc" Style="{StaticResource Nav}" Tag="{StaticResource GTimer}" Content="Concurrency"/>
    <RadioButton x:Name="NavOrphan" Style="{StaticResource Nav}" Tag="{StaticResource GTrash}" Content="Orphans"/>
  </StackPanel></ScrollViewer></DockPanel>
'@

$overlays = @'
<Grid x:Name="Review" Grid.ColumnSpan="2" Grid.RowSpan="3" Background="{DynamicResource Scrim}" Visibility="Collapsed"><Border Margin="44,34" Background="{DynamicResource Bg}" BorderBrush="{DynamicResource StrokeStrong}" BorderThickness="1" CornerRadius="10"><Grid Margin="22,18"><Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
  <DockPanel Margin="0,0,0,14"><Border x:Name="RvBranchBox" DockPanel.Dock="Right" CornerRadius="6" Padding="12,6" VerticalAlignment="Center" Background="{DynamicResource Pressed}"><TextBlock x:Name="RvBranch"/></Border><StackPanel><TextBlock x:Name="RvTitle" Style="{StaticResource H1}" FontSize="19" TextTrimming="CharacterEllipsis"/><TextBlock x:Name="RvSub" Style="{StaticResource Quiet}" Margin="0,2,16,0" TextWrapping="Wrap"/></StackPanel></DockPanel>
  <Grid Grid.Row="1"><Grid.ColumnDefinitions><ColumnDefinition Width="300"/><ColumnDefinition Width="12"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
    <Border Style="{StaticResource Card}" Padding="0"><ListBox x:Name="RvFiles" ItemTemplate="{StaticResource FileRow}" ItemContainerStyle="{StaticResource FileItem}"/></Border>
    <Border Grid.Column="2" Style="{StaticResource Card}" Padding="0"><DockPanel><Border DockPanel.Dock="Top" Padding="14,9" BorderBrush="{DynamicResource Stroke}" BorderThickness="0,0,0,1"><StackPanel><TextBlock x:Name="RvPath" FontWeight="SemiBold" TextTrimming="CharacterEllipsis"/><TextBlock x:Name="RvNote" Style="{StaticResource Quiet}" TextWrapping="Wrap" FontSize="12"/></StackPanel></Border><ListBox x:Name="RvDiff" ItemTemplate="{StaticResource DiffRow}" ItemContainerStyle="{StaticResource PlainRow}" FontFamily="{StaticResource Mono}" FontSize="12.5" ScrollViewer.HorizontalScrollBarVisibility="Auto"/></DockPanel></Border></Grid>
  <Grid Grid.Row="2" Margin="0,14,0,0"><Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions><StackPanel><TextBlock Text="Commit message" Style="{StaticResource Lbl}"/><TextBox x:Name="RvMsg" AutomationProperties.Name="Commit message"/></StackPanel><StackPanel Grid.Column="1" Orientation="Horizontal" VerticalAlignment="Bottom" Margin="16,0,0,0"><Button x:Name="RvCancel" Content="Cancel" Margin="0,0,8,0"/><Button x:Name="RvOk" Style="{StaticResource Primary}" Content="Commit"/></StackPanel></Grid>
</Grid></Border></Grid>
<Grid x:Name="Hist" Grid.ColumnSpan="2" Grid.RowSpan="3" Background="{DynamicResource Scrim}" Visibility="Collapsed"><Border MaxWidth="840" Margin="60,50" Background="{DynamicResource Bg}" BorderBrush="{DynamicResource StrokeStrong}" BorderThickness="1" CornerRadius="10"><Grid Margin="22,18"><Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions><StackPanel Margin="0,0,0,14"><TextBlock Text="Start and stop history" Style="{StaticResource H1}" FontSize="19"/><TextBlock Text="Pick an entry to select the same pipelines again." Style="{StaticResource Quiet}" Margin="0,2,0,0"/></StackPanel><Border Grid.Row="1" Style="{StaticResource Card}" Padding="0"><Grid><ListBox x:Name="HsList" ItemTemplate="{StaticResource HistRow}" ItemContainerStyle="{StaticResource FileItem}"/><TextBlock x:Name="HsEmpty" Text="No starts or stops yet." Style="{StaticResource Quiet}" HorizontalAlignment="Center" VerticalAlignment="Center"/></Grid></Border><StackPanel Grid.Row="2" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,14,0,0"><Button x:Name="HsClose" Content="Close" Margin="0,0,8,0"/><Button x:Name="HsUse" Style="{StaticResource Primary}" Content="Use this selection" IsEnabled="False"/></StackPanel></Grid></Border></Grid>
<Grid x:Name="Dlg" Grid.ColumnSpan="2" Grid.RowSpan="3" Background="{DynamicResource Scrim}" Visibility="Collapsed"><Border Width="520" VerticalAlignment="Center" HorizontalAlignment="Center" MaxHeight="520" Background="{DynamicResource Surface}" BorderBrush="{DynamicResource StrokeStrong}" BorderThickness="1" CornerRadius="10"><DockPanel Margin="22,18"><StackPanel DockPanel.Dock="Bottom" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,18,0,0"><Button x:Name="DgCancel" Content="Cancel" Margin="0,0,8,0"/><Button x:Name="DgOk" Style="{StaticResource Primary}" Content="OK"/></StackPanel><TextBlock x:Name="DgTitle" DockPanel.Dock="Top" Style="{StaticResource H1}" FontSize="17" TextWrapping="Wrap"/><TextBox x:Name="DgText" IsReadOnly="True" BorderThickness="0" Background="Transparent" Padding="0" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto" VerticalContentAlignment="Top" Margin="-2,10,0,0"/></DockPanel></Border></Grid>
<Border x:Name="Toast" Grid.ColumnSpan="2" HorizontalAlignment="Center" VerticalAlignment="Bottom" Margin="0,0,0,22" CornerRadius="8" Padding="16,10" Background="{DynamicResource ToastBg}" Visibility="Collapsed" MaxWidth="680"><TextBlock x:Name="ToastText" Foreground="{DynamicResource ToastText}" TextWrapping="Wrap"/></Border>
'@

$script:Xaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" Title="ADF Bulk Action" Width="1240" Height="800" MinWidth="1020" MinHeight="640" WindowStartupLocation="CenterScreen" Background="{DynamicResource Bg}" Foreground="{DynamicResource Text}" FontFamily="Segoe UI" FontSize="13" UseLayoutRounding="True" SnapsToDevicePixels="True" TextOptions.TextFormattingMode="Display">
$xamlRes
<Grid x:Name="Root"><Grid.ColumnDefinitions><ColumnDefinition Width="216"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions><Grid.RowDefinitions><RowDefinition Height="*"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
  <Border Grid.RowSpan="3" Background="{DynamicResource NavBg}" BorderBrush="{DynamicResource Stroke}" BorderThickness="0,0,1,0" Padding="8,14,8,10">$nav</Border>
  <Grid x:Name="Body" Grid.Column="1" Margin="26,20,26,18">$pgConnect$pgEdit$pgCreate$pgClone$pgMass$pgMigDs$pgMigIr$pgExport$pgOrphan$pgAnnot$pgConc</Grid>
  <Border x:Name="LogBox" Grid.Row="1" Grid.Column="1" Height="190" Background="{DynamicResource Surface}" BorderBrush="{DynamicResource Stroke}" BorderThickness="0,1,0,0" Visibility="Collapsed"><DockPanel><DockPanel DockPanel.Dock="Top" Margin="26,6,14,2"><Button x:Name="BtnLogDir" DockPanel.Dock="Right" Style="{StaticResource Subtle}" Content="Open log folder"/><Button x:Name="BtnLogCopy" DockPanel.Dock="Right" Style="{StaticResource Subtle}" Content="Copy"/><TextBlock Text="Activity log" Style="{StaticResource H2}" VerticalAlignment="Center"/></DockPanel><ListBox x:Name="LogList" ItemTemplate="{StaticResource LogRow}" ItemContainerStyle="{StaticResource PlainRow}" FontFamily="{StaticResource Mono}" FontSize="12" Margin="26,0,8,8"/></DockPanel></Border>
  <Border Grid.Row="2" Grid.Column="1" BorderBrush="{DynamicResource Stroke}" BorderThickness="0,1,0,0" Padding="26,4,14,4"><DockPanel><Button x:Name="BtnLog" DockPanel.Dock="Right" Style="{StaticResource Subtle}" MinHeight="26" Padding="8,2"><StackPanel Orientation="Horizontal"><Path Style="{StaticResource Ico}" Width="14" Height="14" Data="{StaticResource GLog}"/><TextBlock Text="Log" Margin="7,0,0,0"/></StackPanel></Button><Button x:Name="BtnCancelJob" DockPanel.Dock="Right" Style="{StaticResource Subtle}" MinHeight="26" Padding="8,2" Content="Cancel" Visibility="Collapsed"/><TextBlock x:Name="StWhere" DockPanel.Dock="Right" Style="{StaticResource Quiet}" VerticalAlignment="Center" Margin="0,0,12,0"/><ProgressBar x:Name="StBar" DockPanel.Dock="Left" Width="110" Margin="0,0,12,0" VerticalAlignment="Center" Visibility="Collapsed"/><TextBlock x:Name="StText" Text="Ready" Style="{StaticResource Quiet}" VerticalAlignment="Center" TextTrimming="CharacterEllipsis"/></DockPanel></Border>
  $overlays
</Grid></Window>
"@

# -----------------------------------------------------------------
# Window
# -----------------------------------------------------------------
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Xaml, System.Windows.Forms
[AdfTool.Native]::OwnTaskbarIcon('AdfBulkAction')

$xr = New-Object System.Xml.XmlTextReader((New-Object IO.StringReader($script:Xaml)))
$window = [Windows.Markup.XamlReader]::Load($xr)
$ui = @{}
foreach ($m in [regex]::Matches($script:Xaml, 'x:Name="(\w+)"')) {
    $c = $window.FindName($m.Groups[1].Value)
    if ($null -ne $c) { $ui[$m.Groups[1].Value] = $c }
}

$script:Busy     = $false      # a background job is running
$script:Quiet    = $false      # ignore control events while code fills them in
$script:Job      = $null
$script:JobShell = $null
$script:Context  = $null
$script:Target   = $null       # what is loaded: Org, Project, Repo, Branch, At
$script:Res      = @{}         # folder name -> loaded resources
$script:Index    = @{}         # "folder|name" -> resource
$script:Page     = 'Connect'
$script:Handlers = @{}
$script:Pick     = @{}
$script:Overlays = New-Object System.Collections.Stack
$script:LoadedOrg = ''
$script:LogRows  = New-Object 'System.Collections.ObjectModel.ObservableCollection[AdfTool.LogLine]'
$ui.LogList.ItemsSource = $script:LogRows
$script:Folders  = @('trigger', 'pipeline', 'dataset', 'linkedService', 'integrationRuntime', 'dataflow', 'credential', 'adfcdc', 'factory')

# ---- settings ----
$script:Settings = @{ Theme = ''; Org = ''; Project = ''; Repo = ''; Branch = ''; ExportDir = ''; Width = 0; Height = 0; Max = $false }
function Read-Settings {
    if (-not (Test-Path -LiteralPath $script:SettingsFile)) { return }
    try {
        $j = [AdfTool.Json]::Parse([IO.File]::ReadAllText($script:SettingsFile))
        foreach ($k in @($script:Settings.Keys)) { $v = [AdfTool.Json]::Get($j, $k); if ($null -ne $v) { $script:Settings[$k] = $v } }
    } catch { Write-Log "Saved settings could not be read, so defaults are used. $(Get-InnerMessage $_.Exception)" 'WARN' }
}
function Save-Settings {
    try { [IO.File]::WriteAllText($script:SettingsFile, [AdfTool.Json]::Write($script:Settings, '  ', "`r`n")) }
    catch { Write-Log "Settings could not be saved. $(Get-InnerMessage $_.Exception)" 'WARN' }
}

# ---- theme ----
$script:Themes = @{
    Light = @{ Bg = '#F7F7F7'; NavBg = '#EEEEEE'; Surface = '#FFFFFF'; Stroke = '#E3E3E3'; StrokeStrong = '#C9C9C9'; Text = '#1F1F1F'; Text2 = '#555555'; Text3 = '#6F6F6F'; Accent = '#404040'; AccentHover = '#2B2B2B'; OnAccent = '#FFFFFF'; AccentText = '#333333'; AccentSoft = '#DCDCDC'; Hover = '#0D000000'; Pressed = '#16000000'; Danger = '#B3261E'; DangerHover = '#931D16'; OnDanger = '#FFFFFF'; DangerText = '#B3261E'; DangerSoft = '#FBE7E5'; Success = '#176F30'; SuccessSoft = '#DAF2E1'; WarnText = '#8A5300'; WarnSoft = '#FFF0D1'; AddBg = '#DFF5E5'; DelBg = '#FBE5E3'; Scrim = '#73141414'; ToastBg = '#2B2B2B'; ToastText = '#FFFFFF' }
    Dark  = @{ Bg = '#1D1D1D'; NavBg = '#171717'; Surface = '#272727'; Stroke = '#383838'; StrokeStrong = '#525252'; Text = '#EEEEEE'; Text2 = '#B0B0B0'; Text3 = '#949494'; Accent = '#BDBDBD'; AccentHover = '#D4D4D4'; OnAccent = '#161616'; AccentText = '#D6D6D6'; AccentSoft = '#454545'; Hover = '#12FFFFFF'; Pressed = '#1FFFFFFF'; Danger = '#F2837B'; DangerHover = '#F59D97'; OnDanger = '#260604'; DangerText = '#F2938C'; DangerSoft = '#432523'; Success = '#6CCB80'; SuccessSoft = '#1D3A26'; WarnText = '#EDB65C'; WarnSoft = '#40311A'; AddBg = '#1B3A25'; DelBg = '#482422'; Scrim = '#99000000'; ToastBg = '#EEEEEE'; ToastText = '#1D1D1D' }
}
function Set-Theme {
    param([string]$Name)
    $script:Settings.Theme = $Name
    foreach ($k in $script:Themes[$Name].Keys) {
        $b = [System.Windows.Media.SolidColorBrush]::new([System.Windows.Media.ColorConverter]::ConvertFromString($script:Themes[$Name][$k]))   # not New-Object: its wrapper is not a real brush to WPF
        $b.Freeze()
        $window.Resources[$k] = $b
    }
    $ui.ThemeText.Text = $(if ($Name -eq 'Dark') { 'Light theme' } else { 'Dark theme' })
    $h = (New-Object System.Windows.Interop.WindowInteropHelper($window)).Handle
    if ($h -ne [IntPtr]::Zero) { [AdfTool.Native]::DarkTitleBar($h, ($Name -eq 'Dark')) }
}

# ---- one place where every control event lands, so an error is always shown and logged ----
function Invoke-Handler {
    param([string]$Key, $Source, $EventInfo)
    if (-not $script:Handlers.ContainsKey($Key)) { return }
    try { & $script:Handlers[$Key] $Source $EventInfo }
    catch {
        Write-ErrorLog $_ $Key
        $null = Show-Message 'That did not work' (Get-InnerMessage $_.Exception)
    }
}
function On-Click {
    param([string]$Name, [scriptblock]$Do)
    $script:Handlers[$Name] = $Do
    $ui[$Name].Add_Click({ param($s, $e) if (-not $script:Busy) { Invoke-Handler $s.Name $s $e } })
}
function On-Pick {
    param([string]$Name, [scriptblock]$Do)
    $script:Handlers[$Name] = $Do
    $ui[$Name].Add_SelectionChanged({ param($s, $e) if (-not $script:Quiet -and -not $script:Busy) { Invoke-Handler $s.Name $s $e } })
}
function On-Tick {
    param([string]$Name, [scriptblock]$Do)
    $script:Handlers[$Name] = $Do
    $ui[$Name].Add_Checked({ param($s, $e) if (-not $script:Quiet) { Invoke-Handler $s.Name $s $e } })
    $ui[$Name].Add_Unchecked({ param($s, $e) if (-not $script:Quiet -and $s -isnot [System.Windows.Controls.RadioButton]) { Invoke-Handler $s.Name $s $e } })
}
function On-Text {
    param([string]$Name, [scriptblock]$Do)
    $script:Handlers[$Name] = $Do
    $ui[$Name].Add_TextChanged({ param($s, $e) if (-not $script:Quiet) { Invoke-Handler $s.Name $s $e } })
}
function Show-If { param([string]$Name, [bool]$On) $ui[$Name].Visibility = $(if ($On) { 'Visible' } else { 'Collapsed' }) }
function Get-Plural { param([int]$N, [string]$One, [string]$Many = '') if (-not $Many) { $Many = $One + 's' } "$N $(if ($N -eq 1) { $One } else { $Many })" }

# ---- messages inside the window (no separate pop-up windows) ----
function Wait-Overlay {
    param([string]$Name, $Focus)
    $frame = New-Object System.Windows.Threading.DispatcherFrame
    $o = @{ Name = $Name; Frame = $frame; Ok = $false }
    $script:Overlays.Push($o)
    $script:ToastTimer.Stop(); $ui.Toast.Visibility = 'Collapsed'
    $ui[$Name].Visibility = 'Visible'
    $window.UpdateLayout()
    if ($Focus) { $null = $Focus.Focus() }
    [System.Windows.Threading.Dispatcher]::PushFrame($frame)
    $null = $script:Overlays.Pop()
    $ui[$Name].Visibility = 'Collapsed'
    return $o.Ok
}
function Close-Overlay {
    param([bool]$Ok)
    if ($script:Overlays.Count -eq 0) { return }
    $o = $script:Overlays.Peek(); $o.Ok = $Ok; $o.Frame.Continue = $false
}
function Show-Message {
    param([string]$Title, [string]$Text, [string]$Ok = 'OK', [string]$Cancel = '', [switch]$Danger)
    $ui.DgTitle.Text = $Title; $ui.DgText.Text = $Text; $ui.DgOk.Content = $Ok
    $ui.DgOk.Style = $window.FindResource($(if ($Danger) { 'DangerBtn' } else { 'Primary' }))
    $ui.DgCancel.Content = $Cancel; Show-If 'DgCancel' ([bool]$Cancel)
    return (Wait-Overlay 'Dlg' $(if ($Danger) { $ui.DgCancel } else { $ui.DgOk }))
}
$script:ToastTimer = New-Object System.Windows.Threading.DispatcherTimer
$script:ToastTimer.Interval = [TimeSpan]::FromSeconds(5)
$script:ToastTimer.Add_Tick({ $script:ToastTimer.Stop(); $ui.Toast.Visibility = 'Collapsed' })
function Show-Toast { param([string]$Text) $ui.ToastText.Text = $Text; $ui.Toast.Visibility = 'Visible'; $script:ToastTimer.Stop(); $script:ToastTimer.Start() }

# ---- background jobs ----
function Update-JobStatus {
    param($Sync)
    $t = [string]$Sync.Text
    if ([int]$Sync.Total -gt 0) {
        $t = "$t, $($Sync.Processed) of $($Sync.Total)"
        $ui.LoadBar.IsIndeterminate = $false; $ui.LoadBar.Maximum = [int]$Sync.Total; $ui.LoadBar.Value = [int]$Sync.Processed
    }
    $ui.StText.Text = $t
    if ($ui.LoadBar.Visibility -eq 'Visible') { $ui.LoadSub.Text = $t }
}
function Invoke-Job {
    param([string]$Name, [hashtable]$Data, [string]$Text = 'Working', [switch]$CanCancel)
    if ($script:Busy) { throw 'Something else is still running.' }
    $sync = [hashtable]::Synchronized(@{ Text = $Text; Total = 0; Processed = 0; Hits = 0; Cancel = $false; CanCancel = [bool]$CanCancel; Result = $null; Log = [System.Collections.ArrayList]::Synchronized((New-Object System.Collections.ArrayList)) })
    foreach ($k in $Data.Keys) { $sync[$k] = $Data[$k] }
    $script:Busy = $true; $script:Job = $sync
    $ui.Body.IsHitTestVisible = $false; $window.Cursor = [System.Windows.Input.Cursors]::AppStarting
    $ui.StText.Text = $Text; $ui.StBar.IsIndeterminate = $true; Show-If 'StBar' $true; Show-If 'BtnCancelJob' $CanCancel
    $rs = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspace($Host)
    $ps = [System.Management.Automation.PowerShell]::Create()
    try {
        $rs.Open(); $ps.Runspace = $rs; $script:JobShell = $ps
        $null = $ps.AddScript($script:Lib.ToString() + "`n& {" + $script:Jobs[$Name].ToString() + "} `$args[0]").AddArgument($sync)
        $ar = $ps.BeginInvoke()
        $frame = New-Object System.Windows.Threading.DispatcherFrame
        $timer = New-Object System.Windows.Threading.DispatcherTimer
        $timer.Interval = [TimeSpan]::FromMilliseconds(80)
        $timer.Tag = @{ Ar = $ar; Frame = $frame; Sync = $sync }
        $timer.Add_Tick({ param($s, $e) $t = $s.Tag; try { Update-JobStatus $t.Sync } catch { }; if ($t.Ar.IsCompleted) { $s.Stop(); $t.Frame.Continue = $false } })
        $timer.Start()
        [System.Windows.Threading.Dispatcher]::PushFrame($frame)
        try { $null = $ps.EndInvoke($ar) }
        catch { if ($sync.Cancel) { throw 'Cancelled.' } else { throw (Get-InnerMessage $_.Exception) } }
    } finally {
        foreach ($l in @($sync.Log)) { Write-Log $l 'WARN' }
        $script:JobShell = $null; $script:Busy = $false; $script:Job = $null
        $ui.Body.IsHitTestVisible = $true; $window.Cursor = $null
        $ui.StText.Text = 'Ready'; $ui.StBar.IsIndeterminate = $false; Show-If 'StBar' $false; Show-If 'BtnCancelJob' $false
        $ps.Dispose(); $rs.Dispose()
    }
    return $sync
}

# ---- sign in ----
function Get-AdoToken {
    $tenant = @{}; if ($script:TenantId) { $tenant.TenantId = $script:TenantId }
    $t = (Get-AzAccessToken -ResourceUrl $script:AdoResource @tenant -ErrorAction Stop -WarningAction SilentlyContinue).Token
    if ($t -isnot [System.Security.SecureString]) { return [string]$t }
    $p = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($t)
    try { return [Runtime.InteropServices.Marshal]::PtrToStringBSTR($p) } finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($p) }
}
function Complete-SignIn {
    $script:Context = Get-AzContext
    $ui.AcctTitle.Text = [string]$script:Context.Account.Id
    $ui.AcctSub.Text   = 'Signed in.'
    $ui.BtnSignIn.Content = 'Switch account'
    $ui.BtnSignIn.Style = $window.FindResource([System.Windows.Controls.Button])
    Write-Log "Signed in as $($script:Context.Account.Id)" 'SUCCESS'
    Read-Orgs
}
function Invoke-SilentSignIn {
    # Uses the sign-in Azure PowerShell already saved on this PC. Opens nothing.
    $ctx = Get-AzContext -ErrorAction SilentlyContinue
    # A tenant given as a domain name cannot be compared with the saved ID; asking for a token settles it.
    $id = [guid]::Empty
    $other = $script:TenantId -and [guid]::TryParse($script:TenantId, [ref]$id) -and $ctx -and $ctx.Tenant -and $ctx.Tenant.Id -ne $script:TenantId
    if ($null -eq $ctx -or $null -eq $ctx.Account -or $other) { Write-Log 'No saved sign-in to use.'; return $false }
    try { $null = Get-AdoToken } catch { Write-Log "The saved sign-in has expired. $(Get-InnerMessage $_.Exception)"; return $false }
    Complete-SignIn
    return $true
}
function Invoke-SignIn {
    param([switch]$Browser)
    $ui.AcctSub.Text = $(if ($Browser) { 'Finish signing in in your browser.' } else { 'Finish in the Windows sign-in box. If you do not see it, check behind this window.' })
    try {
        $s = Invoke-Job 'SignIn' @{ TenantId = $script:TenantId; UseBrowser = [bool]$Browser; Note = '' } 'Waiting for you to sign in' -CanCancel
        if ($s.Note) { Write-Log $s.Note 'WARN' }
    } catch {
        $m = Get-InnerMessage $_.Exception
        $ui.AcctSub.Text = $(if ($script:Context) { 'Signed in.' } else { 'Uses the Windows sign-in box, so no browser tab opens.' })
        if ($m -match 'cancel') { Write-Log 'Sign-in was cancelled.' 'WARN'; return }
        Write-ErrorLog $_ 'Sign-in'
        if ($Browser) { $null = Show-Message 'Sign-in failed' $m }
        elseif (Show-Message 'The Windows sign-in box did not work' "$m`n`nYou can sign in with your browser instead." 'Use the browser' 'Cancel') { Invoke-SignIn -Browser }
        return
    }
    Complete-SignIn
}

# ---- repository choice ----
function Set-Combo {
    param([string]$Name, [array]$Items, [string]$Select = '', [string]$Empty = '')
    $script:Quiet = $true
    try {
        $c = $ui[$Name]
        $c.ItemsSource = [string[]]@($Items)
        $c.SelectedIndex = -1
        $i = [Array]::IndexOf([string[]]@($Items), $Select)
        if ($i -ge 0) { $c.SelectedIndex = $i }
        $c.IsEnabled = @($Items).Count -gt 0
    } finally { $script:Quiet = $false }
}
function Clear-Combos { param([string[]]$Names) foreach ($n in $Names) { Set-Combo $n @() } }
function Read-Orgs {
    $orgs = @()
    try { $orgs = @((Invoke-Job 'Orgs' @{ Token = Get-AdoToken; VsspsRoot = $script:VsspsRoot } 'Finding your Azure DevOps organizations').Result) }
    catch { Write-Log "The organization list could not be read, so type the name if it is missing. $(Get-InnerMessage $_.Exception)" 'WARN' }
    foreach ($x in @($script:DefaultOrg, $script:Settings.Org)) { if ($x -and $orgs -notcontains $x) { $orgs += $x } }
    $pick = $(if ($script:DefaultOrg) { $script:DefaultOrg } elseif ($script:Settings.Org) { $script:Settings.Org } elseif ($orgs.Count -eq 1) { $orgs[0] } else { '' })
    $pick = [string]($orgs | Where-Object { $_ -eq $pick } | Select-Object -First 1)   # the list's own spelling
    Set-Combo 'CmbOrg' $orgs $pick
    if ($pick) { Read-Projects $pick; return }
    $script:LoadedOrg = ''
    Clear-Loaded; Clear-Combos 'CmbProject', 'CmbRepo', 'CmbBranch'
    Write-Log 'Choose your Azure DevOps organization, or type its name and press Enter.'
    Update-Controls
}
function Read-Projects {
    param([string]$Org)
    $script:LoadedOrg = $Org
    Clear-Loaded; Clear-Combos 'CmbProject', 'CmbRepo', 'CmbBranch'
    $r = @((Invoke-Job 'Projects' @{ Token = Get-AdoToken; AdoRoot = $script:AdoRoot; Org = $Org } "Loading projects in $Org").Result)
    Write-Log "$(Get-Plural $r.Count 'project') in $Org"
    $want = $(if ($Org -eq $script:Settings.Org) { $script:Settings.Project } else { '' })
    Set-Combo 'CmbProject' $r $want
    if ($ui.CmbProject.SelectedItem) { Read-Repos }
}
function Read-Repos {
    Clear-Loaded; Clear-Combos 'CmbRepo', 'CmbBranch'
    $p = [string]$ui.CmbProject.SelectedItem
    $r = @((Invoke-Job 'Repos' @{ Token = Get-AdoToken; AdoRoot = $script:AdoRoot; Org = $script:LoadedOrg; Project = $p } "Loading repositories in $p").Result)
    $want = $(if ($p -eq $script:Settings.Project) { $script:Settings.Repo } else { '' })
    if (-not $want -and $r.Count -eq 1) { $want = $r[0] }
    Set-Combo 'CmbRepo' $r $want
    if ($ui.CmbRepo.SelectedItem) { Read-Branches }
}
function Read-Branches {
    Clear-Loaded; Clear-Combos 'CmbBranch'
    $p = [string]$ui.CmbProject.SelectedItem; $n = [string]$ui.CmbRepo.SelectedItem
    $r = @((Invoke-Job 'Branches' @{ Token = Get-AdoToken; AdoRoot = $script:AdoRoot; Org = $script:LoadedOrg; Project = $p; Repo = $n } "Loading branches in $n").Result)
    $want = ''
    if ($n -eq $script:Settings.Repo) { $want = $script:Settings.Branch }
    if ($r -notcontains $want) { $want = [string](@('main', 'master', 'collaboration') | Where-Object { $r -contains $_ } | Select-Object -First 1) }
    Set-Combo 'CmbBranch' $r $want
    Update-Controls
}

# ---- load ----
function Clear-Loaded {
    # A different repository or branch was chosen, so nothing loaded earlier may be committed to it.
    # Ticks and the trigger open on the Create page belong to what was loaded, so they go too.
    if ($script:Target) {
        $script:Quiet = $true
        try { foreach ($p in @($script:Pick.Values)) { $p.Clear() } } finally { $script:Quiet = $false }
        Reset-CreateForm
    }
    $script:Target = $null; $script:Res = @{}; $script:Index = @{}
    $ui.LoadSub.Text = 'Nothing loaded yet.'
    Show-If 'Tiles' $false; Show-If 'BadFiles' $false
    Update-Controls
}
function Get-Res { param([string]$Folder) if ($script:Res.ContainsKey($Folder)) { , @($script:Res[$Folder]) } else { , @() } }
function Find-Res { param([string]$Folder, [string]$Name) $script:Index["$Folder|$Name"] }
function Set-Resources {
    param([array]$All)
    $script:Res = @{}; $script:Index = @{}
    foreach ($g in ($All | Group-Object Type)) { $script:Res[$g.Name] = @($g.Group | Sort-Object Name) }
    foreach ($r in $All) { $script:Index["$($r.Type)|$($r.Name)"] = $r }
}
function Read-Resources {
    $t = @{ Org = $script:LoadedOrg; Project = [string]$ui.CmbProject.SelectedItem; Repo = [string]$ui.CmbRepo.SelectedItem; Branch = [string]$ui.CmbBranch.SelectedItem }
    if (-not $t.Project -or -not $t.Repo -or -not $t.Branch) { $null = Show-Message 'Pick a repository first' 'Choose a project, repository and branch, then load.'; return }
    Write-Log "Loading $($t.Org) / $($t.Project) / $($t.Repo) @ $($t.Branch)"
    Show-If 'LoadBar' $true; $ui.LoadBar.IsIndeterminate = $true
    $clock = [Diagnostics.Stopwatch]::StartNew()
    try {
        $s = Invoke-Job 'Load' (@{ Token = Get-AdoToken; AdoRoot = $script:AdoRoot; CacheDir = $script:CacheDir; Folders = $script:Folders; Tip = '' } + $t) 'Listing files' -CanCancel
        $t.At = Get-Date
        $t.Tip = $s.Tip
        $script:Target = $t
        Set-Resources @($s.Result)
        foreach ($k in 'Org', 'Project', 'Repo', 'Branch') { $script:Settings[$k] = $t[$k] }
        Save-Settings
        Write-Log "Loaded $(Get-Plural @($s.Result).Count 'file') in $([Math]::Round($clock.Elapsed.TotalSeconds, 1)) seconds ($($s.Hits) from the cache)" 'SUCCESS'
        foreach ($r in @($s.Result | Where-Object { $_.Error })) { Write-Log "$($r.Path): $($r.Error)" 'WARN' }
        Update-Pages
    } catch {
        $m = Get-InnerMessage $_.Exception
        if ($m -eq 'Cancelled.') { Write-Log 'Loading was cancelled.' 'WARN' } else { throw }
    } finally { Show-If 'LoadBar' $false; Update-LoadCard; Update-Controls }
}
function Update-LoadCard {
    if (-not $script:Target) { $ui.LoadSub.Text = 'Nothing loaded yet.'; return }
    $ui.LoadSub.Text = "$($script:Target.Repo) @ $($script:Target.Branch), loaded at $($script:Target.At.ToString('HH:mm'))."
    $ui.NTrig.Text = (Get-Res 'trigger').Count; $ui.NPipe.Text = (Get-Res 'pipeline').Count; $ui.NDs.Text = (Get-Res 'dataset').Count
    $ui.NLs.Text = (Get-Res 'linkedService').Count; $ui.NDf.Text = (Get-Res 'dataflow').Count; $ui.NIr.Text = (Get-Res 'integrationRuntime').Count
    Show-If 'Tiles' $true
    $bad = @($script:Index.Values | Where-Object { $_.Error } | Sort-Object Path)
    if ($bad.Count -gt 0) { $ui.BadFilesText.Text = "$(Get-Plural $bad.Count 'file') could not be read, so this tool will not change $(if ($bad.Count -eq 1) { 'it' } else { 'them' }):`n" + ((@($bad | Select-Object -First 6) | ForEach-Object { "$($_.Path)  $($_.Error)" }) -join "`n") + $(if ($bad.Count -gt 6) { "`nand $($bad.Count - 6) more (see the log)" }) }
    Show-If 'BadFiles' ($bad.Count -gt 0)
}
function Update-Controls {
    $on = $null -ne $script:Target
    foreach ($n in 'Edit', 'Create', 'Clone', 'Mass', 'MigDs', 'MigIr', 'Export', 'Annot', 'Conc', 'Orphan') { $ui["Nav$n"].IsEnabled = $on }
    $ui.CmbOrg.IsEnabled = $null -ne $script:Context
    $ready = $null -ne $ui.CmbBranch.SelectedItem
    $ui.BtnLoad.IsEnabled = $ready
    $ui.BtnLoad.Content = $(if ($on) { 'Load again' } else { 'Load resources' })
    $ui.StWhere.Text = $(if ($on) { "$($script:Target.Repo) @ $($script:Target.Branch)" } else { '' })
    if (-not $on -and $script:Page -ne 'Connect') { $ui.NavConnect.IsChecked = $true }
}

# ---- list cards ----
function New-Picker {
    param([string]$Id, [switch]$Single, [switch]$Multi)
    $p = New-Object AdfTool.Picker; $p.Id = $Id
    $script:Pick[$Id] = $p
    if ($Single) { $ui["${Id}List"].ItemsSource = $p.Roots; if ($Multi) { $ui["${Id}List"].SelectionMode = 'Extended' } }
    else {
        $ui["${Id}Tree"].ItemsSource = $p.Roots
        $ui["${Id}All"].Add_Click({ param($s, $e) $script:Pick[($s.Name -replace 'All$', '')].CheckVisible($true) })
        $ui["${Id}None"].Add_Click({ param($s, $e) $script:Pick[($s.Name -replace 'None$', '')].CheckOnly($null) })
        $ui["${Id}Tree"].Add_PreviewKeyDown({ param($s, $e) if ($e.Key -eq 'Space' -and $s.SelectedItem) { $s.SelectedItem.IsChecked = -not ($s.SelectedItem.IsChecked -eq $true); $e.Handled = $true } })
    }
    $ui["${Id}Search"].Add_TextChanged({ param($s, $e) $k = $s.Name -replace 'Search$', ''; $script:Pick[$k].SetFilter($s.Text); Update-PickerHead $k })
    $p.add_Changed({ param($s, $e) Update-PickerHead $s.Id; Invoke-Handler "$($s.Id).Changed" $s $e })
}
function Update-PickerHead {
    param([string]$Id)
    $p = $script:Pick[$Id]; $n = $p.Count; $v = $p.VisibleCount
    if ($ui.ContainsKey("${Id}List")) { $ui["${Id}Count"].Text = $(if ($v -ne $n) { "$v of $n" } else { "$n" }) }
    else {
        $c = $p.CheckedCount; $h = $p.HiddenCheckedCount
        $ui["${Id}Count"].Text = $(if ($c -eq 0) { "$n" } elseif ($h -gt 0) { "$c of $n selected, $h hidden by the filter" } else { "$c of $n selected" })
        $ui["${Id}All"].Content = $(if ($v -ne $n) { "Select $v shown" } else { 'Select all' })
    }
    $ui["${Id}Empty"].Text = $(if ($n -eq 0) { $script:EmptyText[$Id] } elseif ($v -eq 0) { 'Nothing matches the filter.' } else { '' })
    Show-If "${Id}Empty" ($v -eq 0)
}
$script:EmptyText = @{ EdTrig = 'This branch has no triggers.'; EdOn = 'No pipelines on this trigger.'; EdOff = ''; ClTrig = 'This branch has no triggers.'; MsHit = 'Select pipelines on the left to see the triggers that run them.'; MigDs = 'Choose the linked service to move from.'; MigIr = 'Choose the runtime to move from.'; Or = 'Nothing to clean up.' }
function Set-Picker {
    # Rows: @{ Folder; Name; Sub; State; Tag }. Keeps what was ticked and the filter.
    param([string]$Id, [array]$Rows, [switch]$Fresh)
    $p = $script:Pick[$Id]
    $keep = $(if ($Fresh) { @() } else { $p.CheckedNames() })
    $p.Clear()
    foreach ($r in $Rows) { $n = $p.Add([string]$r.Folder, [string]$r.Name, [string]$r.Sub, $r.Tag); if ($r.State) { $n.State = $r.State }; if ($r.Badge) { $n.Badge = $r.Badge } }
    if (@($keep).Count -gt 0) { $p.CheckOnly($keep) }
    $p.SetFilter($ui["${Id}Search"].Text)
    Update-PickerHead $Id
}
function Get-PipelineRows { foreach ($p in (Get-Res 'pipeline')) { @{ Folder = $p.Folder; Name = $p.Name; Tag = $p; Badge = $(if ($p.Error) { 'Unreadable' }) } } }
$script:TypeNames = @{ ScheduleTrigger = 'Schedule'; TumblingWindowTrigger = 'Tumbling window'; BlobEventsTrigger = 'Storage event'; CustomEventsTrigger = 'Custom event' }
function Get-TriggerSub {
    param($T)
    if ($T.Error) { return 'Could not be read' }
    $n = $(if ($script:TypeNames.ContainsKey($T.TriggerType)) { $script:TypeNames[$T.TriggerType] } else { $T.TriggerType })
    (@($n, $T.Schedule, (Get-Plural @($T.Pipelines).Count 'pipeline')) | Where-Object { $_ }) -join ', '
}
function Get-TriggerRows { foreach ($t in (Get-Res 'trigger')) { @{ Folder = ''; Name = $t.Name; Sub = Get-TriggerSub $t; State = $t.RuntimeState; Tag = $t } } }
function Set-List {
    param([string]$Id, [array]$Rows)
    $l = $ui["${Id}List"]; $was = $(if ($l.SelectedItem) { $l.SelectedItem.Name } else { '' })
    $script:Quiet = $true
    try {
        Set-Picker $Id $Rows -Fresh
        if ($was) { foreach ($n in $script:Pick[$Id].Roots) { if ($n.Name -eq $was) { $l.SelectedItem = $n; break } } }
    } finally { $script:Quiet = $false }
}
function Update-Pages {
    $pl = @(Get-PipelineRows); $tr = @(Get-TriggerRows)
    Set-List 'EdTrig' $tr; Set-List 'ClTrig' $tr
    foreach ($i in 'Cr', 'Cl', 'Ms', 'AnPl', 'Co', 'ExPl') { Set-Picker $i $pl }
    foreach ($i in 'AnTr', 'ExTr') { Set-Picker $i $tr }
    Set-Picker 'ExDs' @(foreach ($d in (Get-Res 'dataset')) { @{ Folder = $d.Folder; Name = $d.Name; Sub = $d.LinkedService; Tag = $d } })
    Set-Picker 'ExLs' @(foreach ($d in (Get-Res 'linkedService')) { @{ Folder = ''; Name = $d.Name; Sub = $d.IntegrationRuntime; Tag = $d } })
    Set-Picker 'ExDf' @(foreach ($d in (Get-Res 'dataflow')) { @{ Folder = $d.Folder; Name = $d.Name; Tag = $d } })
    Set-Combo 'CrLoad' (@('A blank trigger') + @((Get-Res 'trigger') | ForEach-Object { $_.Name })) $(if ($script:CrBase) { $script:CrBase.Name } else { 'A blank trigger' })
    if ($null -eq $ui.CrLoad.SelectedItem) { Reset-CreateForm }
    elseif ($script:CrBase) {
        # The trigger open on the Create page may have been committed or reloaded since it was opened.
        $fresh = Find-Res 'trigger' $script:CrBase.Name
        if ($fresh.Error) { Reset-CreateForm }
        elseif ($fresh.ObjectId -ne $script:CrBase.ObjectId -or $fresh.Raw -cne $script:CrBase.Raw) { Read-CreateBase }
        else { $script:CrBase = $fresh }
    }
    $ls = @((Get-Res 'linkedService') | ForEach-Object { $_.Name })
    foreach ($c in 'MigDsFrom', 'MigDsTo') { Set-Combo $c $ls ([string]$ui[$c].SelectedItem) }
    $ir = @(@('AutoResolveIntegrationRuntime') + @((Get-Res 'integrationRuntime') | ForEach-Object { $_.Name }) + @((Get-Res 'linkedService') | ForEach-Object { $_.IntegrationRuntime }) | Where-Object { $_ } | Sort-Object -Unique)
    foreach ($c in 'MigIrFrom', 'MigIrTo') { Set-Combo $c $ir ([string]$ui[$c].SelectedItem) }
    Read-EditTrigger; Update-CloneInfo; Update-MassList; Update-MigDs; Update-MigIr; Update-Orphans; Update-Notes
    Update-LoadCard; Update-Controls
}
function Update-Notes {
    $n = $script:Pick['Cr'].CheckedCount;  $ui.CreateNote.Text = $(if ($n) { "Runs $(Get-Plural $n 'pipeline')." } else { 'Select at least one pipeline.' })
    $n = $script:Pick['Cl'].CheckedCount;  $ui.CloneNote.Text  = $(if ($n) { "Makes $(Get-Plural $n 'copy' 'copies')." } else { 'Select the pipelines to make copies for.' })
    $a = $script:Pick['AnPl'].CheckedCount; $b = $script:Pick['AnTr'].CheckedCount; $ui.AnNote.Text = "$(Get-Plural $a 'pipeline') and $(Get-Plural $b 'trigger') selected."
    $n = $script:Pick['Co'].CheckedCount;  $ui.CoNote.Text = "$(Get-Plural $n 'pipeline') selected."
    $n = $script:Pick['Or'].CheckedCount;  $ui.OrNote.Text = "$(Get-Plural $n 'item') selected."
    foreach ($i in 'MigDs', 'MigIr') { $ui["${i}Note"].Text = "$(Get-Plural $script:Pick[$i].CheckedCount $(if ($i -eq 'MigDs') { 'dataset' } else { 'linked service' })) selected." }
    $t = 0; foreach ($i in 'ExPl', 'ExTr', 'ExDs', 'ExLs', 'ExDf') { $t += $script:Pick[$i].CheckedCount }
    $ui.BtnExport.Content = $(if ($t) { "Export $t" } else { 'Export' })
}

# -----------------------------------------------------------------
# Changes: build, review, commit
# -----------------------------------------------------------------
function New-Change {
    # $null when the edit would not change anything.
    param([string]$Kind, $Resource, [string]$Path = '', $Json = $null, [string]$Note = '')
    $c = New-Object AdfTool.ChangeItem
    $c.Kind = $Kind; $c.Note = $Note; $c.OldText = ''; $c.NewText = ''
    if ($Resource) { $Path = $Resource.Path; $c.ExpectedId = $Resource.ObjectId; $c.OldText = $Resource.Raw }
    $c.Path = $Path; $c.Folder = $Path.Trim('/').Split('/')[0]; $c.FileName = [IO.Path]::GetFileNameWithoutExtension($Path)
    $c.KindLabel = @{ add = 'New'; edit = 'Edit'; delete = 'Delete' }[$Kind] + ' ' + @{ trigger = 'trigger'; pipeline = 'pipeline'; dataset = 'dataset'; linkedService = 'linked service' }[$c.Folder]
    $before = $c.OldText
    if ($Kind -eq 'add') { $c.NewText = [AdfTool.Json]::Write($Json, "`t", "`n") }
    if ($Kind -eq 'edit') {
        $c.NewText = [AdfTool.Json]::WriteLike($Json, $c.OldText)
        # Compare with the old file in the same layout, so only real changes show.
        $before = [AdfTool.Json]::WriteLike($Resource.Json, $c.OldText)
        if ($before -ceq $c.NewText) { return $null }
        if ($before -cne $c.OldText) { $c.Note = ($c.Note + ' The layout of this file (spacing, escapes or number format) will also be tidied, which this view does not show.').Trim() }
    }
    $c.Diff = [AdfTool.Diff]::Compare($before, $c.NewText, 3)
    $c.Stat = "+$($c.Diff.Added) -$($c.Diff.Removed)"
    return $c
}
function Copy-Json { param($Resource) if ($Resource.Error) { throw "$($Resource.Path) could not be read: $($Resource.Error)" } [AdfTool.Json]::Parse($Resource.Raw) }
function Show-Review {
    param([string]$Title, [string]$Message, [array]$Changes, [string]$Sub = '')
    $del = @($Changes | Where-Object { $_.Kind -eq 'delete' }).Count
    $ui.RvTitle.Text = $Title
    $ui.RvSub.Text = (@((Get-Plural $Changes.Count 'file'), $Sub) | Where-Object { $_ }) -join '. '
    $ui.RvBranch.Text = "Commits to $($script:Target.Repo) @ $($script:Target.Branch)"
    $ui.RvMsg.Text = $Message
    $ui.RvOk.Content = $(if ($del -eq $Changes.Count) { "Delete $(Get-Plural $del 'file')" } else { "Commit $(Get-Plural $Changes.Count 'file')" })
    $ui.RvOk.Style = $window.FindResource($(if ($del) { 'DangerBtn' } else { 'Primary' }))
    $ui.RvFiles.ItemsSource = [AdfTool.ChangeItem[]]$Changes
    $ui.RvFiles.SelectedIndex = 0
    $ok = Wait-Overlay 'Review' $ui.RvFiles
    $ui.RvFiles.ItemsSource = $null; $ui.RvDiff.ItemsSource = $null
    if (-not $ok) { return $null }
    $m = $ui.RvMsg.Text.Trim(); if (-not $m) { $m = $Message }
    return $m
}
function Submit-Changes {
    # Shows the review, commits, then updates what is loaded. Returns $true when committed.
    param([string]$Title, [string]$Message, [array]$Changes, [string]$Sub = '', [string]$NoChange = 'Nothing to change. Everything you picked is already set that way.')
    $Changes = @($Changes | Where-Object { $null -ne $_ })
    if ($Changes.Count -eq 0) { Show-Toast $NoChange; return $false }
    $m = Show-Review $Title $Message $Changes $Sub
    if (-not $m) { return $false }
    $t = $script:Target
    Write-Log "Committing to $($t.Repo) @ $($t.Branch): $m"
    $plain = @(foreach ($c in $Changes) { @{ Path = $c.Path; Folder = $c.Folder; Kind = $c.Kind; NewText = $c.NewText; ExpectedId = $c.ExpectedId } })
    $s = Invoke-Job 'Commit' @{ Token = Get-AdoToken; AdoRoot = $script:AdoRoot; Org = $t.Org; Project = $t.Project; Repo = $t.Repo; Branch = $t.Branch; Message = $m; Changes = $plain; Conflicts = @(); CommitId = ''; Ids = @{}; BaseTip = $t.Tip; PushedOn = '' } 'Committing'
    if (@($s.Conflicts).Count -gt 0) {
        foreach ($x in $s.Conflicts) { Write-Log $x 'WARN' }
        $list = (@($s.Conflicts | Select-Object -First 12) -join "`n") + $(if (@($s.Conflicts).Count -gt 12) { "`nand $(@($s.Conflicts).Count - 12) more" })
        if (Show-Message 'Git has newer changes, so nothing was committed' "$list`n`nLoad again to get the latest files, then redo this change." 'Load again' 'Not now') { Read-Resources }
        return $false
    }
    # Only move the loaded tip forward when nobody else committed in between.
    if ($s.CommitId -and $s.PushedOn -eq $t.Tip) { $t.Tip = $s.CommitId }
    $all = @{}; foreach ($r in $script:Index.Values) { $all[$r.Path] = $r }
    foreach ($c in $Changes) {
        if ($c.Kind -eq 'delete') { $all.Remove($c.Path); continue }
        $all[$c.Path] = New-AdfResource $c.Folder $c.Path ([string]$s.Ids[$c.Path]) $c.NewText ''
    }
    Set-Resources @($all.Values)
    $id = ([string]$s.CommitId); if ($id.Length -gt 8) { $id = $id.Substring(0, 8) }
    Write-Log "Committed $(Get-Plural $Changes.Count 'file') as $id" 'SUCCESS'
    foreach ($c in $Changes) { Write-Log "  $($c.KindLabel): $($c.FileName) ($($c.Stat))" 'DEBUG' }
    Update-Pages
    Show-Toast "Committed $(Get-Plural $Changes.Count 'file') to $($t.Branch) ($id)."
    return $true
}
function Get-Skipped { param([array]$Bad) $b = @($Bad | Where-Object { $_ }); if ($b.Count) { "Skipping $(Get-Plural $b.Count 'file') that could not be read: $((@($b | Select-Object -First 3) | ForEach-Object { $_.Name }) -join ', ')" } else { '' } }

# -----------------------------------------------------------------
# Edit a trigger
# -----------------------------------------------------------------
$script:EdTrigger = $null
$script:EdNames   = New-Object 'System.Collections.Generic.List[string]'
function Read-EditTrigger {
    $n = $ui.EdTrigList.SelectedItem
    $script:EdTrigger = $(if ($n) { $n.Tag } else { $null })
    $script:EdNames.Clear()
    if ($script:EdTrigger) { foreach ($x in $script:EdTrigger.Pipelines) { $script:EdNames.Add($x) } }
    Update-EditLists
}
function Update-EditLists {
    $t = $script:EdTrigger
    $was = @($(if ($t) { $t.Pipelines } else { @() }))
    $on = @(foreach ($x in $script:EdNames) { @{ Name = $x; Badge = $(if ($was -notcontains $x) { 'Adding' } elseif (-not (Find-Res 'pipeline' $x)) { 'Not in this branch' }) } })
    $off = @(); if ($t) { $off = @(foreach ($p in (Get-Res 'pipeline')) { if ($script:EdNames -notcontains $p.Name) { @{ Name = $p.Name; Sub = $p.Folder; Badge = $(if ($was -contains $p.Name) { 'Removing' }) } } }) }
    Set-Picker 'EdOn' $on -Fresh; Set-Picker 'EdOff' $off -Fresh
    $add = @($script:EdNames | Where-Object { $was -notcontains $_ }).Count; $rem = @($was | Where-Object { $script:EdNames -notcontains $_ }).Count
    $ui.EdName.Text = $(if ($t) { $t.Name } else { 'Pick a trigger' })
    $ui.EdInfo.Text = $(if ($t) { Get-TriggerSub $t } else { 'Its pipelines show below.' })
    $ui.EdPill.DataContext = $(if ($t) { $ui.EdTrigList.SelectedItem } else { $null }); $ui.EdState.Text = $(if ($t) { $t.RuntimeState } else { '' })
    Show-If 'EdPill' ([bool]($t -and $t.RuntimeState))
    $ui.EditNote.Text = $(if ($add + $rem) { (@($(if ($add) { "$add to add" }), $(if ($rem) { "$rem to remove" })) | Where-Object { $_ }) -join ', ' } else { '' })
    $ok = $null -ne $t -and -not $t.Error
    $ui.BtnEdit.IsEnabled = $ok -and ($add + $rem) -gt 0
    $ui.BtnDelTrig.IsEnabled = $ok -and $script:EdNames.Count -eq 0
    $ui.BtnAddPl.IsEnabled = $ok; $ui.BtnRemPl.IsEnabled = $ok
}
function Move-Pipelines {
    param([switch]$Off)
    $sel = @($(if ($Off) { $ui.EdOnList } else { $ui.EdOffList }).SelectedItems | Where-Object { $_.IsVisible } | ForEach-Object { $_.Name })
    if ($sel.Count -eq 0 -or -not $script:EdTrigger) { return }
    foreach ($x in $sel) { if ($Off) { $null = $script:EdNames.Remove($x) } elseif ($script:EdNames -notcontains $x) { $script:EdNames.Add($x) } }
    Update-EditLists
}
function New-PipelineRef { param([string]$Name) [pscustomobject][ordered]@{ pipelineReference = [pscustomobject][ordered]@{ referenceName = $Name; type = 'PipelineReference' } } }
function Set-TriggerPipelines {
    # Keeps the existing entries (and their parameters) and only adds or drops what changed.
    param($Json, [string[]]$Names)
    $p = [AdfTool.Json]::Get($Json, 'properties')
    # A trigger may list one pipeline more than once with different parameters, so entries are queued per name.
    $have = @{}
    foreach ($x in @([AdfTool.Json]::Get($p, 'pipelines')) + @([AdfTool.Json]::Get($p, 'pipeline'))) {
        $n = [AdfTool.Json]::Text($x, 'pipelineReference.referenceName')
        if ($n) { if (-not $have.ContainsKey($n)) { $have[$n] = New-Object System.Collections.Queue }; $have[$n].Enqueue($x) }
    }
    $list = @(foreach ($n in $Names) { if ($have.ContainsKey($n) -and $have[$n].Count) { $have[$n].Dequeue() } else { New-PipelineRef $n } })
    if ([AdfTool.Json]::Text($p, 'type') -eq 'TumblingWindowTrigger') {
        if ($list.Count -gt 1) { throw 'A tumbling window trigger can run only one pipeline.' }
        if ($list.Count -eq 0) { throw 'A tumbling window trigger must keep a pipeline. Delete the trigger instead.' }
        [AdfTool.Json]::Remove($p, 'pipelines')
        [AdfTool.Json]::Set($p, 'pipeline', $list[0])
    } else {
        [AdfTool.Json]::Remove($p, 'pipeline')   # left over when the type was changed from tumbling window
        [AdfTool.Json]::Set($p, 'pipelines', [object[]]$list)
    }
}
function Submit-Edit {
    $t = $script:EdTrigger; $was = @($t.Pipelines)
    $j = Copy-Json $t
    Set-TriggerPipelines $j ([string[]]$script:EdNames)
    $add = @($script:EdNames | Where-Object { $was -notcontains $_ }); $rem = @($was | Where-Object { $script:EdNames -notcontains $_ })
    $note = (@($(if ($add) { "Adds $($add -join ', ')." }), $(if ($rem) { "Removes $($rem -join ', ')." })) | Where-Object { $_ }) -join ' '
    $null = Submit-Changes "Change pipelines on $($t.Name)" "ADF Bulk Action: update pipelines on trigger $($t.Name) (added $($add.Count), removed $($rem.Count))" @(New-Change 'edit' $t -Json $j -Note $note)
}
function Submit-DeleteTrigger {
    $t = $script:EdTrigger
    $users = @((Get-Res 'trigger') | Where-Object { $_.Name -ne $t.Name -and @($_.Refs) -contains "TriggerReference|$($t.Name)" })
    $note = 'Deletes this trigger from the branch. You can only get it back from Git history.'
    if ($users.Count) { $note += " These triggers depend on it: $(($users | ForEach-Object { $_.Name }) -join ', ')." }
    $null = Submit-Changes "Delete $($t.Name)" "ADF Bulk Action: delete trigger $($t.Name)" @(New-Change 'delete' $t -Note $note)
}

# -----------------------------------------------------------------
# Create a trigger
# -----------------------------------------------------------------
$script:CrBase  = $null
$script:CrFirst = @{}
$script:Problems = New-Object 'System.Collections.Generic.List[string]'
$script:DateForms = [string[]]@('yyyy-MM-dd HH:mm:ss', 'yyyy-MM-dd HH:mm', 'yyyy-MM-dd', 'yyyy-MM-dd HH:mm:ss.FFFFFFF')
function ConvertTo-Date { param([string]$Text) $d = [DateTime]::MinValue; $x = ($Text.Trim() -replace 'T', ' ').TrimEnd('Z'); if ([DateTime]::TryParseExact($x, $script:DateForms, [Globalization.CultureInfo]::InvariantCulture, 'None', [ref]$d)) { $d } else { $null } }
function Add-Problem { param([string]$Name, [string]$Text) $script:Problems.Add($Text); $ui[$Name].SetResourceReference([System.Windows.Controls.Control]::BorderBrushProperty, 'Danger') }
function Read-Date { param([string]$Name, [string]$Label, [switch]$Optional) $t = $ui[$Name].Text.Trim(); if (-not $t -and $Optional) { return $null } $d = ConvertTo-Date $t; if ($null -eq $d) { Add-Problem $Name "$Label must look like 2026-12-31 06:00:00." } $d }
function Read-Int { param([string]$Name, [string]$Label, [int]$Min, [int]$Max) $n = 0; if ([int]::TryParse($ui[$Name].Text.Trim(), [ref]$n) -and $n -ge $Min -and $n -le $Max) { return $n } Add-Problem $Name "$Label must be a whole number from $Min to $Max."; return $Min }
function Read-IntList {
    param([string]$Name, [string]$Label, [int]$Max)
    $out = @()
    foreach ($x in ($ui[$Name].Text -split '[,\s]+' | Where-Object { $_ })) { $n = 0; if ([int]::TryParse($x, [ref]$n) -and $n -ge 0 -and $n -le $Max) { $out += $n } else { Add-Problem $Name "$Label must be numbers from 0 to $Max, separated by commas."; break } }
    @($out | Sort-Object -Unique)
}
function Test-Problems { if ($script:Problems.Count -eq 0) { return $true } $null = Show-Message 'Fix these first' ($script:Problems -join "`n"); return $false }
$script:Days = @('Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday')
function Get-CreateType { if ($ui.CrTumb.IsChecked) { 'TumblingWindowTrigger' } elseif ($ui.CrBlob.IsChecked) { 'BlobEventsTrigger' } else { 'ScheduleTrigger' } }
function Update-CreateForm {
    $t = Get-CreateType
    Show-If 'PnSched' ($t -eq 'ScheduleTrigger'); Show-If 'PnTumb' ($t -eq 'TumblingWindowTrigger'); Show-If 'PnBlob' ($t -eq 'BlobEventsTrigger')
    $f = [string]$ui.ScFreq.SelectedItem
    Show-If 'PnDays' ($f -eq 'Week'); Show-If 'PnTimes' ($f -in 'Day', 'Week', 'Month')
}
function Reset-CreateForm {
    $script:CrBase = $null; $script:CrFirst = @{}
    $script:Quiet = $true
    try {
        if ($ui.CrLoad.Items.Count) { $ui.CrLoad.SelectedIndex = 0 }
        $ui.CrName.Text = ''; $ui.CrSched.IsChecked = $true; $ui.CrStart.IsChecked = $false
        $ui.ScInt.Text = '1'; $ui.ScFreq.SelectedItem = 'Day'; $ui.ScTz.SelectedItem = 'UTC'
        $ui.ScStart.Text = (Get-Date).Date.AddDays(1).ToString('yyyy-MM-dd HH:mm:ss', [Globalization.CultureInfo]::InvariantCulture); $ui.ScEnd.Text = ''; $ui.ScHours.Text = ''; $ui.ScMins.Text = ''
        foreach ($d in $script:Days) { $ui["D$d"].IsChecked = $d -notlike 'S*' }
        $ui.TwInt.Text = '1'; $ui.TwFreq.SelectedItem = 'Hour'; $ui.TwStart.Text = [DateTime]::UtcNow.Date.ToString('yyyy-MM-dd HH:mm:ss', [Globalization.CultureInfo]::InvariantCulture); $ui.TwDelay.Text = '00:00:00'; $ui.TwConc.Text = '1'; $ui.TwRetry.Text = '0'; $ui.TwWait.Text = '30'
        $ui.BlScope.Text = ''; $ui.BlBegin.Text = ''; $ui.BlEnd.Text = ''; $ui.BlMade.IsChecked = $true; $ui.BlGone.IsChecked = $false; $ui.BlEmpty.IsChecked = $true
    } finally { $script:Quiet = $false }
    Update-CreateForm
}
function Read-CreateBase {
    # Fills the whole form from an existing trigger, including its schedule.
    $n = [string]$ui.CrLoad.SelectedItem
    if (-not $n -or $ui.CrLoad.SelectedIndex -le 0) { Reset-CreateForm; $script:Pick['Cr'].CheckOnly($null); return }
    $t = Find-Res 'trigger' $n
    if (-not $t -or $t.Error) { throw "$n could not be read, so it cannot be edited here." }
    if (-not @{ ScheduleTrigger = 1; TumblingWindowTrigger = 1; BlobEventsTrigger = 1 }.ContainsKey($t.TriggerType)) { Reset-CreateForm; $null = Show-Message 'That type is not supported here' "$n is a $($t.TriggerType). This page handles schedule, tumbling window and storage event triggers."; return }
    Reset-CreateForm
    $script:Quiet = $true
    try {
        $ui.CrLoad.SelectedItem = $n; $script:CrBase = $t; $ui.CrName.Text = $t.Name; $ui.CrStart.IsChecked = $t.RuntimeState -eq 'Started'
        $j = $t.Json; $show = { param($v) ([string]$v -replace 'T', ' ') -replace 'Z$', '' -replace '\.0+$', '' }
        switch ($t.TriggerType) {
            'ScheduleTrigger' {
                $r = [AdfTool.Json]::Get($j, 'properties.typeProperties.recurrence')
                $ui.ScInt.Text = [AdfTool.Json]::Text($r, 'interval'); $ui.ScFreq.SelectedItem = [AdfTool.Json]::Text($r, 'frequency')
                $tz = [AdfTool.Json]::Text($r, 'timeZone'); if (-not $tz) { $tz = 'UTC' }
                if ($ui.ScTz.Items -notcontains $tz) { $ui.ScTz.ItemsSource = [string[]](@($ui.ScTz.ItemsSource) + $tz) }
                $ui.ScTz.SelectedItem = $tz
                $ui.ScStart.Text = & $show ([AdfTool.Json]::Get($r, 'startTime')); $ui.ScEnd.Text = & $show ([AdfTool.Json]::Get($r, 'endTime'))
                $ui.ScHours.Text = @([AdfTool.Json]::Get($r, 'schedule.hours') | Where-Object { $null -ne $_ }) -join ', '; $ui.ScMins.Text = @([AdfTool.Json]::Get($r, 'schedule.minutes') | Where-Object { $null -ne $_ }) -join ', '
                $wd = @([AdfTool.Json]::Get($r, 'schedule.weekDays') | Where-Object { $null -ne $_ }); foreach ($d in $script:Days) { $ui["D$d"].IsChecked = $wd -contains $d }
                $script:CrFirst = @{ Start = $ui.ScStart.Text; End = $ui.ScEnd.Text; Tz = $tz }
            }
            'TumblingWindowTrigger' {
                $r = [AdfTool.Json]::Get($j, 'properties.typeProperties'); $ui.CrTumb.IsChecked = $true
                $f = [AdfTool.Json]::Text($r, 'frequency'); if ($ui.TwFreq.Items -notcontains $f) { $ui.TwFreq.ItemsSource = [string[]](@($ui.TwFreq.ItemsSource) + $f) }
                $ui.TwInt.Text = [AdfTool.Json]::Text($r, 'interval'); $ui.TwFreq.SelectedItem = $f; $ui.TwStart.Text = & $show ([AdfTool.Json]::Get($r, 'startTime'))
                foreach ($x in @(@('TwDelay', 'delay', '00:00:00'), @('TwConc', 'maxConcurrency', '1'), @('TwRetry', 'retryPolicy.count', '0'), @('TwWait', 'retryPolicy.intervalInSeconds', '30'))) { $v = [AdfTool.Json]::Text($r, $x[1]); $ui[$x[0]].Text = $(if ($v) { $v } else { $x[2] }) }
                $script:CrFirst = @{ Start = $ui.TwStart.Text }
            }
            'BlobEventsTrigger' {
                $r = [AdfTool.Json]::Get($j, 'properties.typeProperties'); $ui.CrBlob.IsChecked = $true
                $ui.BlScope.Text = [AdfTool.Json]::Text($r, 'scope'); $ui.BlBegin.Text = [AdfTool.Json]::Text($r, 'blobPathBeginsWith'); $ui.BlEnd.Text = [AdfTool.Json]::Text($r, 'blobPathEndsWith')
                $ev = @([AdfTool.Json]::Get($r, 'events')); $ui.BlMade.IsChecked = $ev -contains 'Microsoft.Storage.BlobCreated'; $ui.BlGone.IsChecked = $ev -contains 'Microsoft.Storage.BlobDeleted'
                $ui.BlEmpty.IsChecked = [AdfTool.Json]::Get($r, 'ignoreEmptyBlobs') -eq $true
            }
        }
    } finally { $script:Quiet = $false }
    $script:Pick['Cr'].CheckOnly([string[]]$t.Pipelines)
    Update-CreateForm
}
# ADF needs a trailing Z for UTC and none for any other time zone.
function Format-AdfTime { param([DateTime]$At, [string]$Zone = 'UTC') $At.ToString('yyyy-MM-ddTHH:mm:ss', [Globalization.CultureInfo]::InvariantCulture) + $(if ($Zone -eq 'UTC') { 'Z' } else { '' }) }
function Set-OrRemove { param($Parent, [string]$Name, $Value) if ($null -eq $Value -or ($Value -is [array] -and $Value.Count -eq 0)) { [AdfTool.Json]::Remove($Parent, $Name) } else { [AdfTool.Json]::Set($Parent, $Name, $Value) } }
function Submit-Create {
    $script:Problems.Clear()
    $name = $ui.CrName.Text.Trim(); $type = Get-CreateType; $names = $script:Pick['Cr'].CheckedNames(); $base = $script:CrBase
    if (-not $name) { Add-Problem 'CrName' 'Enter a trigger name.' }
    elseif ($name -notmatch '^[A-Za-z0-9_][A-Za-z0-9_ \-]{0,259}$') { Add-Problem 'CrName' 'A trigger name can use letters, numbers, spaces, hyphens and underscores.' }
    $edit = $base -and $base.Name -eq $name
    if ($edit) { $name = $base.Name }   # keeps the name in step with the file name
    if (-not $edit -and $name -and (Find-Res 'trigger' $name)) { Add-Problem 'CrName' "$name already exists. To change it, choose it under Start from." }
    if ($type -eq 'TumblingWindowTrigger') { if ($names.Count -ne 1) { $script:Problems.Add('A tumbling window trigger runs exactly one pipeline. Select one.') } }
    elseif ($names.Count -eq 0) { $script:Problems.Add('Select at least one pipeline.') }

    $j = $(if ($base) { Copy-Json $base } else { [pscustomobject][ordered]@{ name = $name; properties = [pscustomobject][ordered]@{ annotations = @(); runtimeState = 'Stopped'; pipelines = @(); type = $type; typeProperties = [pscustomobject]@{} } } })
    $p = [AdfTool.Json]::Get($j, 'properties')
    if ($base -and $base.TriggerType -ne $type) { [AdfTool.Json]::Set($p, 'type', $type); [AdfTool.Json]::Set($p, 'typeProperties', [pscustomobject]@{}) }
    if ($type -eq 'TumblingWindowTrigger' -and -not $base) { [AdfTool.Json]::Remove($p, 'pipelines') }
    [AdfTool.Json]::Set($j, 'name', $name)
    $state = $(if ($ui.CrStart.IsChecked) { 'Started' } else { 'Stopped' })
    if (-not $edit -or ($base.RuntimeState -eq 'Started') -ne ($state -eq 'Started')) { [AdfTool.Json]::Set($p, 'runtimeState', $state) }
    $tp = [AdfTool.Json]::Get($p, 'typeProperties')

    switch ($type) {
        'ScheduleTrigger' {
            $f = [string]$ui.ScFreq.SelectedItem; $tz = [string]$ui.ScTz.SelectedItem
            $n = Read-Int 'ScInt' 'The interval' 1 1000; $start = Read-Date 'ScStart' 'The start time'; $end = Read-Date 'ScEnd' 'The end time' -Optional
            if ($start -and $end -and $end -le $start) { Add-Problem 'ScEnd' 'The end time must be after the start time.' }
            $r = [AdfTool.Json]::Get($tp, 'recurrence'); if ($null -eq $r) { $r = [pscustomobject]@{}; [AdfTool.Json]::Set($tp, 'recurrence', $r) }
            $same = [AdfTool.Json]::Text($r, 'frequency') -eq $f
            [AdfTool.Json]::Set($r, 'frequency', $f); [AdfTool.Json]::Set($r, 'interval', $n)
            foreach ($x in @(@('startTime', $start, 'ScStart', 'Start'), @('endTime', $end, 'ScEnd', 'End'))) {
                $old = [AdfTool.Json]::Text($r, $x[0])
                $keep = $old -and $ui[$x[2]].Text -eq $script:CrFirst[$x[3]] -and $tz -eq $script:CrFirst.Tz -and ($old.EndsWith('Z') -eq ($tz -eq 'UTC'))
                if (-not $keep) { Set-OrRemove $r $x[0] $(if ($x[1]) { Format-AdfTime $x[1] $tz }) }
            }
            [AdfTool.Json]::Set($r, 'timeZone', $tz)
            $sc = [AdfTool.Json]::Get($r, 'schedule')
            if ($f -in 'Day', 'Week', 'Month') {
                if ($null -eq $sc) { $sc = [pscustomobject]@{} }
                Set-OrRemove $sc 'minutes' ([object[]]@(Read-IntList 'ScMins' 'Minutes' 59)); Set-OrRemove $sc 'hours' ([object[]]@(Read-IntList 'ScHours' 'Hours' 23))
                # Assigned to a variable so that a single day stays a list.
                $days = $null; if ($f -eq 'Week') { $days = [object[]]@($script:Days | Where-Object { $ui["D$_"].IsChecked }) }
                Set-OrRemove $sc 'weekDays' $days
                if ($f -ne 'Month') { [AdfTool.Json]::Remove($sc, 'monthDays'); [AdfTool.Json]::Remove($sc, 'monthlyOccurrences') }
                if (@($sc.PSObject.Properties).Count) { [AdfTool.Json]::Set($r, 'schedule', $sc) } else { [AdfTool.Json]::Remove($r, 'schedule') }
            } elseif (-not $same) { [AdfTool.Json]::Remove($r, 'schedule') }
        }
        'TumblingWindowTrigger' {
            $n = Read-Int 'TwInt' 'The window size' 1 1000; $start = Read-Date 'TwStart' 'The start time'; $conc = Read-Int 'TwConc' 'Max at once' 1 50; $cnt = Read-Int 'TwRetry' 'Retries' 0 1000; $wait = Read-Int 'TwWait' 'Retry wait' 30 86400
            $span = [TimeSpan]::Zero; $delay = $ui.TwDelay.Text.Trim(); if (-not [TimeSpan]::TryParse($delay, [Globalization.CultureInfo]::InvariantCulture, [ref]$span) -or $delay -notmatch ':') { Add-Problem 'TwDelay' 'The delay must look like 00:15:00.' }
            if ([string]$ui.TwFreq.SelectedItem -eq 'Minute' -and $n -lt 5) { Add-Problem 'TwInt' 'A tumbling window must be at least 5 minutes.' }
            [AdfTool.Json]::Set($tp, 'frequency', [string]$ui.TwFreq.SelectedItem); [AdfTool.Json]::Set($tp, 'interval', $n)
            if ($start -and -not ($ui.TwStart.Text -eq $script:CrFirst.Start -and [AdfTool.Json]::Text($tp, 'startTime').EndsWith('Z'))) { [AdfTool.Json]::Set($tp, 'startTime', (Format-AdfTime $start)) }
            [AdfTool.Json]::Set($tp, 'delay', $delay); [AdfTool.Json]::Set($tp, 'maxConcurrency', $conc)
            $rp = [AdfTool.Json]::Get($tp, 'retryPolicy'); if ($null -eq $rp) { $rp = [pscustomobject]@{}; [AdfTool.Json]::Set($tp, 'retryPolicy', $rp) }
            if ($cnt -gt 0 -or $null -ne [AdfTool.Json]::Get($rp, 'count')) { [AdfTool.Json]::Set($rp, 'count', $cnt) }
            [AdfTool.Json]::Set($rp, 'intervalInSeconds', $wait)
        }
        'BlobEventsTrigger' {
            $scope = $ui.BlScope.Text.Trim(); if ($scope -notmatch '^/subscriptions/.+/storageAccounts/[^/]+$') { Add-Problem 'BlScope' 'Enter the full storage account resource ID, starting with /subscriptions/.' }
            $ev = @(); if ($ui.BlMade.IsChecked) { $ev += 'Microsoft.Storage.BlobCreated' }; if ($ui.BlGone.IsChecked) { $ev += 'Microsoft.Storage.BlobDeleted' }
            if ($ev.Count -eq 0) { $script:Problems.Add('Choose at least one event: created or deleted.') }
            $b = $ui.BlBegin.Text.Trim(); $e = $ui.BlEnd.Text.Trim(); if (-not $b -and -not $e) { Add-Problem 'BlBegin' 'Fill in at least one of the two path filters.' }
            Set-OrRemove $tp 'blobPathBeginsWith' $(if ($b) { $b }); Set-OrRemove $tp 'blobPathEndsWith' $(if ($e) { $e })
            [AdfTool.Json]::Set($tp, 'ignoreEmptyBlobs', [bool]$ui.BlEmpty.IsChecked); [AdfTool.Json]::Set($tp, 'scope', $scope); [AdfTool.Json]::Set($tp, 'events', [object[]]$ev)
        }
    }
    if (-not (Test-Problems)) { return }
    $lost = @()
    if ($edit -and $type -ne 'TumblingWindowTrigger') {   # a tumbling window has one pipeline, so picking another replaces it
        # Keep the original order, and keep pipelines this branch does not have (the list cannot show those).
        $lost  = @($base.Pipelines | Where-Object { -not (Find-Res 'pipeline' $_) })
        $names = [string[]]@(@($base.Pipelines | Where-Object { $names -contains $_ -or $lost -contains $_ }) + @($names | Where-Object { $base.Pipelines -notcontains $_ }))
    }
    Set-TriggerPipelines $j $names
    if ($edit) { $null = Submit-Changes "Change $name" "ADF Bulk Action: update trigger $name" @(New-Change 'edit' $base -Json $j -Note $(if ($lost.Count) { "Keeps $($lost -join ', '), which is not in this branch. Remove it on the Edit a trigger page." })) -NoChange 'Nothing to change. The trigger already has these settings.' }
    else { $null = Submit-Changes "Create $name" "ADF Bulk Action: create trigger $name for $(Get-Plural $names.Count 'pipeline')" @(New-Change 'add' $null -Path "/trigger/$name.json" -Json $j) }
}

# -----------------------------------------------------------------
# Bulk clone
# -----------------------------------------------------------------
$script:ClWhen = @('Same as the original', 'Now', 'Choose a time')
function Update-CloneInfo {
    param([switch]$NewSource)
    $n = $ui.ClTrigList.SelectedItem; $t = $(if ($n) { $n.Tag } else { $null })
    $ui.ClName.Text = $(if ($t) { $t.Name } else { 'Pick a trigger to copy' }); $ui.ClInfo.Text = $(if ($t) { Get-TriggerSub $t } else { ' ' })
    $timed = $t -and $t.TriggerType -in 'ScheduleTrigger', 'TumblingWindowTrigger'
    Show-If 'PnClStart' ([bool]$timed)
    # A tumbling window with an old start time would back-fill every missed window, so it defaults to now.
    # A schedule keeps its start time, because that also sets the time of day it runs.
    if ($NewSource -and $timed) { $script:Quiet = $true; $ui.ClWhen.SelectedIndex = $(if ($t.TriggerType -eq 'TumblingWindowTrigger') { 1 } else { 0 }); $script:Quiet = $false }
    $w = $ui.ClWhen.SelectedIndex
    Show-If 'ClStart' ($w -eq 2)
    $txt = ''
    if ($w -eq 0 -and $timed) { $r = [AdfTool.Json]::Get($t.Json, 'properties.typeProperties.recurrence'); if ($null -eq $r) { $r = [AdfTool.Json]::Get($t.Json, 'properties.typeProperties') }; $txt = ([AdfTool.Json]::Text($r, 'startTime') -replace 'T', ' ') + ' ' + [AdfTool.Json]::Text($r, 'timeZone') }
    if ($w -eq 2) { $d = ConvertTo-Date $ui.ClStart.Text; $txt = $(if ($d) { 'your time, ' + [DateTime]::SpecifyKind($d, 'Local').ToUniversalTime().ToString('yyyy-MM-dd HH:mm') + ' UTC' } else { 'for example 2026-12-31 06:00:00' }) }
    $ui.ClUtc.Text = $txt.Trim()
}
function Submit-Clone {
    $n = $ui.ClTrigList.SelectedItem; $names = $script:Pick['Cl'].CheckedNames()
    if (-not $n) { $null = Show-Message 'Pick a trigger' 'Choose the trigger to copy on the left.'; return }
    if ($names.Count -eq 0) { $null = Show-Message 'Pick pipelines' 'Select at least one pipeline to make a copy for.'; return }
    $t = $n.Tag; $utc = $null
    if ($ui.ClStrip.IsChecked -and $t.TriggerType -eq 'TumblingWindowTrigger' -and @($t.Pipelines | Where-Object { $names -contains $_ }).Count) {
        $null = Show-Message 'A tumbling window trigger must keep its pipeline' 'Turn off "Remove these pipelines from the original". You can delete the original afterwards on the Edit a trigger page.'; return
    }
    if ($t.TriggerType -in 'ScheduleTrigger', 'TumblingWindowTrigger') {
        if ($ui.ClWhen.SelectedIndex -eq 1) { $utc = [DateTime]::UtcNow }
        if ($ui.ClWhen.SelectedIndex -eq 2) { $script:Problems.Clear(); $d = Read-Date 'ClStart' 'The start time'; if (-not (Test-Problems)) { return }; $utc = [DateTime]::SpecifyKind($d, 'Local').ToUniversalTime() }
    }
    $changes = @(foreach ($pl in $names) {
        $new = '{0}_{1}' -f $pl, [guid]::NewGuid().ToString('N').Substring(0, 8)
        $j = Copy-Json $t; $p = [AdfTool.Json]::Get($j, 'properties')
        [AdfTool.Json]::Set($j, 'name', $new)
        Set-TriggerPipelines $j @($pl)
        [AdfTool.Json]::Set($p, 'runtimeState', $(if ($ui.ClRun.IsChecked) { 'Started' } else { 'Stopped' }))
        if ($utc) {
            $r = [AdfTool.Json]::Get($p, 'typeProperties.recurrence')
            if ($null -ne $r) {
                $tz = [AdfTool.Json]::Text($r, 'timeZone'); if (-not $tz) { $tz = 'UTC' }
                $at = $(if ($tz -eq 'UTC') { $utc } else { [TimeZoneInfo]::ConvertTimeFromUtc($utc, [TimeZoneInfo]::FindSystemTimeZoneById($tz)) })
                [AdfTool.Json]::Set($r, 'startTime', (Format-AdfTime $at $tz))
            } else { [AdfTool.Json]::Set([AdfTool.Json]::Get($p, 'typeProperties'), 'startTime', (Format-AdfTime $utc)) }
        }
        New-Change 'add' $null -Path "/trigger/$new.json" -Json $j -Note "Copy of $($t.Name) that runs $pl."
    })
    if ($ui.ClStrip.IsChecked) {
        $j = Copy-Json $t
        Set-TriggerPipelines $j ([string[]]@($t.Pipelines | Where-Object { $names -notcontains $_ }))
        $c = New-Change 'edit' $t -Json $j -Note 'Removes the copied pipelines from the original.'
        if ($c) { $changes += $c }
    }
    $null = Submit-Changes "Copy $($t.Name) for $(Get-Plural $names.Count 'pipeline')" "ADF Bulk Action: clone trigger $($t.Name) for $(Get-Plural $names.Count 'pipeline')" $changes
}

# -----------------------------------------------------------------
# Start or stop
# -----------------------------------------------------------------
function Get-MassState { if ($ui.MsStart.IsChecked) { 'Started' } elseif ($ui.MsStop.IsChecked) { 'Stopped' } else { '' } }
function Get-MassTriggers {
    $want = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    foreach ($n in $script:Pick['Ms'].CheckedNames()) { $null = $want.Add($n) }
    if ($want.Count -eq 0) { return }
    foreach ($t in (Get-Res 'trigger')) { foreach ($n in $t.Pipelines) { if ($want.Contains($n)) { $t; break } } }
}
function Update-MassList {
    $to = Get-MassState; $picked = $script:Pick['Ms'].CheckedNames(); $n = 0
    $rows = @(foreach ($t in @(Get-MassTriggers)) {
        $other = @($t.Pipelines | Where-Object { $picked -notcontains $_ }).Count
        $done = $to -and $t.RuntimeState -eq $to; if ($to -and -not $done) { $n++ }
        @{ Name = $t.Name; State = $(if ($t.RuntimeState) { $t.RuntimeState } else { 'Not set' }); Tag = $t; Sub = (Get-TriggerSub $t) + $(if ($other) { ". Also runs $(Get-Plural $other 'pipeline') you did not pick" }); Badge = $(if ($done) { 'No change' } elseif ($to -eq 'Started') { 'Will start' } elseif ($to) { 'Will stop' }) }
    })
    Set-Picker 'MsHit' $rows -Fresh
    if ($picked.Count -and $rows.Count -eq 0) { $ui.MsHitEmpty.Text = 'No trigger runs the pipelines you picked.' }
    $ui.MsHitTitle.Text = $(if ($to -eq 'Started') { 'Triggers to start' } elseif ($to) { 'Triggers to stop' } else { 'Triggers that will change' })
    $ui.MassNote.Text = $(if (-not $to) { 'Choose Start or Stop.' } elseif ($rows.Count) { "$n of $(Get-Plural $rows.Count 'trigger') will change." } else { '' })
    $ui.BtnMass.IsEnabled = $n -gt 0
}
function Submit-Mass {
    $to = Get-MassState; $verb = $(if ($to -eq 'Started') { 'Start' } else { 'Stop' }); $picked = $script:Pick['Ms'].CheckedNames()
    $hit = @(Get-MassTriggers | Where-Object { $_.RuntimeState -ne $to }); $bad = @($hit | Where-Object { $_.Error })
    $changes = @(foreach ($t in $hit) { if ($t.Error) { continue } $j = Copy-Json $t; [AdfTool.Json]::Set([AdfTool.Json]::Get($j, 'properties'), 'runtimeState', $to); New-Change 'edit' $t -Json $j })
    if (Submit-Changes "$verb $(Get-Plural $changes.Count 'trigger')" "ADF Bulk Action: $($verb.ToLower()) $(Get-Plural $changes.Count 'trigger') for $(Get-Plural $picked.Count 'pipeline')" $changes (Get-Skipped $bad)) {
        $h = @(@(Read-History) + [pscustomobject][ordered]@{ Timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'; Action = $verb; SelectedPipelines = [string[]]$picked; AffectedTriggers = [string[]]@($hit | Where-Object { -not $_.Error } | ForEach-Object { $_.Name }) } | Select-Object -Last 200)
        try { [IO.File]::WriteAllText($script:HistoryFile, [AdfTool.Json]::Write([object[]]$h, '  ', "`r`n")) } catch { Write-Log "History could not be saved. $(Get-InnerMessage $_.Exception)" 'WARN' }
    }
}
function Read-History {
    if (-not (Test-Path -LiteralPath $script:HistoryFile)) { return }
    try { [AdfTool.Json]::Parse([IO.File]::ReadAllText($script:HistoryFile)) | Where-Object { $_ } } catch { Write-Log "History could not be read. $(Get-InnerMessage $_.Exception)" 'WARN' }
}
function Get-HistoryNames {
    # PowerShell 5.1 sometimes saved a list as { value: [...], Count: n }.
    param($Entry, [string]$Name)
    $v = [AdfTool.Json]::Get($Entry, "$Name.value"); if ($null -eq $v) { $v = [AdfTool.Json]::Get($Entry, $Name) }
    @($v | Where-Object { $_ } | ForEach-Object { [string]$_ })
}
function Show-History {
    $rows = @(foreach ($e in @(Read-History)) { $p = @(Get-HistoryNames $e 'SelectedPipelines'); $t = @(Get-HistoryNames $e 'AffectedTriggers'); [pscustomobject]@{ When = [AdfTool.Json]::Text($e, 'Timestamp'); Action = [AdfTool.Json]::Text($e, 'Action'); Counts = "$(Get-Plural $p.Count 'pipeline'), $(Get-Plural $t.Count 'trigger')"; Names = $p -join ', '; Pipelines = $p } })
    [Array]::Reverse($rows)
    $ui.HsList.ItemsSource = [object[]]$rows; Show-If 'HsEmpty' ($rows.Count -eq 0); $ui.HsUse.IsEnabled = $false
    if (-not (Wait-Overlay 'Hist' $ui.HsClose)) { return }
    $r = $ui.HsList.SelectedItem; if (-not $r) { return }
    $ui.MsSearch.Text = ''
    if ($r.Action -eq 'Start') { $ui.MsStart.IsChecked = $true } else { $ui.MsStop.IsChecked = $true }
    $script:Pick['Ms'].CheckOnly([string[]]$r.Pipelines)
    $gone = @($r.Pipelines | Where-Object { -not (Find-Res 'pipeline' $_) }).Count
    if ($gone) { Show-Toast "$(Get-Plural $gone 'pipeline') from that entry no longer exist$(if ($gone -eq 1) { 's' }) in this branch." }
}

# -----------------------------------------------------------------
# Move datasets / linked services
# -----------------------------------------------------------------
function Update-MigDs { $f = [string]$ui.MigDsFrom.SelectedItem; Set-Picker 'MigDs' @(foreach ($d in (Get-Res 'dataset')) { if ($f -and $d.LinkedService -eq $f) { @{ Folder = $d.Folder; Name = $d.Name; Tag = $d } } }); if ($f -and $script:Pick['MigDs'].Count -eq 0) { $ui.MigDsEmpty.Text = "No datasets use $f." }; Update-Notes }
function Update-MigIr { $f = [string]$ui.MigIrFrom.SelectedItem; Set-Picker 'MigIr' @(foreach ($d in (Get-Res 'linkedService')) { if ($f -and $d.IntegrationRuntime -eq $f) { @{ Name = $d.Name; Sub = [AdfTool.Json]::Text($d.Json, 'properties.type'); Tag = $d } } }); if ($f -and $script:Pick['MigIr'].Count -eq 0) { $ui.MigIrEmpty.Text = "No linked services use $f." }; Update-Notes }
function Submit-Migration {
    param([string]$Id)
    $from = [string]$ui["${Id}From"].SelectedItem; $to = [string]$ui["${Id}To"].SelectedItem; $sel = @($script:Pick[$Id].Checked() | ForEach-Object { $_.Tag })
    if (-not $from -or -not $to) { $null = Show-Message 'Choose both sides' 'Pick where to move from and where to move to.'; return }
    if ($from -eq $to) { $null = Show-Message 'Both sides are the same' 'Pick a different target.'; return }
    if ($sel.Count -eq 0) { $null = Show-Message 'Nothing selected' 'Select at least one item to move.'; return }
    if ($Id -eq 'MigDs') {
        $a = Find-Res 'linkedService' $from; $b = Find-Res 'linkedService' $to; $ta = [AdfTool.Json]::Text($a.Json, 'properties.type'); $tb = [AdfTool.Json]::Text($b.Json, 'properties.type')
        $warn = $(if ($ta -ne $tb) { "Careful: $from is $ta but $to is $tb, so these datasets may not work" } else { '' })
        $c = @(foreach ($d in $sel) { $j = Copy-Json $d; [AdfTool.Json]::Set([AdfTool.Json]::Get($j, 'properties.linkedServiceName'), 'referenceName', $to); New-Change 'edit' $d -Json $j })
        $c = @($c | Where-Object { $_ })
        $null = Submit-Changes "Move $(Get-Plural $c.Count 'dataset') to $to" "ADF Bulk Action: move $(Get-Plural $c.Count 'dataset') from $from to $to" $c $warn
    } else {
        $c = @(foreach ($d in $sel) {
            $j = Copy-Json $d; $p = [AdfTool.Json]::Get($j, 'properties')
            if ($to -eq 'AutoResolveIntegrationRuntime') { [AdfTool.Json]::Remove($p, 'connectVia') }   # ADF shows "auto resolve" as no connectVia at all
            else { [AdfTool.Json]::Set($p, 'connectVia', [pscustomobject][ordered]@{ referenceName = $to; type = 'IntegrationRuntimeReference' }) }
            New-Change 'edit' $d -Json $j
        })
        $c = @($c | Where-Object { $_ })
        $null = Submit-Changes "Move $(Get-Plural $c.Count 'linked service') to $to" "ADF Bulk Action: move $(Get-Plural $c.Count 'linked service') from $from to $to" $c
    }
}

# -----------------------------------------------------------------
# Export
# -----------------------------------------------------------------
$script:RefFolder = @{ DatasetReference = 'dataset'; LinkedServiceReference = 'linkedService'; PipelineReference = 'pipeline'; DataFlowReference = 'dataflow'; IntegrationRuntimeReference = 'integrationRuntime'; TriggerReference = 'trigger'; CredentialReference = 'credential' }
function Get-ExportSet {
    $set = [ordered]@{}; $todo = New-Object System.Collections.Queue
    foreach ($i in 'ExPl', 'ExTr', 'ExDs', 'ExLs', 'ExDf') { foreach ($n in $script:Pick[$i].Checked()) { $todo.Enqueue($n.Tag) } }
    while ($todo.Count) {
        $r = $todo.Dequeue(); if ($set.Contains($r.Path)) { continue }
        $set[$r.Path] = $r
        if (-not $ui.ExDeps.IsChecked) { continue }
        foreach ($x in $r.Refs) { $k, $n = $x -split '\|', 2; $f = $script:RefFolder[$k]; if ($f) { $q = Find-Res $f $n; if ($q) { $todo.Enqueue($q) } } }
    }
    , @($set.Values)
}
function Invoke-Export {
    $dir = $ui.ExDir.Text.Trim(); $set = Get-ExportSet
    if ($set.Count -eq 0) { $null = Show-Message 'Nothing selected' 'Select at least one item to export.'; return }
    if (-not $dir) { Select-ExportDir; $dir = $ui.ExDir.Text.Trim(); if (-not $dir) { return } }
    if (-not [IO.Path]::IsPathRooted($dir)) { $null = Show-Message 'Use a full path' 'Enter the whole folder path, for example C:\Exports\ADF.'; return }
    $utf = New-Object Text.UTF8Encoding($false); $bad = '[' + [regex]::Escape(-join [IO.Path]::GetInvalidFileNameChars()) + ']'; $n = 0; $skip = @()
    foreach ($r in $set) {
        if (-not $r.Raw) { $skip += $r; continue }
        $to = [IO.Path]::Combine($dir, $r.Type)
        if ($r.Type -eq 'pipeline' -and $r.Folder) { foreach ($part in $r.Folder.Split('/')) {
            $safe = ($part -replace $bad, '_').Trim()
            if ($safe -match '^\.+$') { $safe = '_' }   # a folder called ".." must not leave the export folder
            $to = [IO.Path]::Combine($to, $safe) } }
        $null = [IO.Directory]::CreateDirectory($to)
        [IO.File]::WriteAllText([IO.Path]::Combine($to, "$($r.Name).json"), $r.Raw, $utf); $n++
    }
    $script:Settings.ExportDir = $dir; Save-Settings
    Write-Log "Exported $(Get-Plural $n 'file') to $dir" 'SUCCESS'
    if ($skip.Count) { $null = Show-Message "Saved $(Get-Plural $n 'file'), but not everything" "These could not be downloaded, so they were not saved:`n$((@($skip) | ForEach-Object { $_.Path }) -join "`n")" } else { Show-Toast "Saved $(Get-Plural $n 'file') to $dir" }
}
function Select-ExportDir {
    $d = New-Object System.Windows.Forms.FolderBrowserDialog
    try { $d.Description = 'Choose the folder to save the JSON files to'; $d.ShowNewFolderButton = $true; if ($ui.ExDir.Text -and (Test-Path -LiteralPath $ui.ExDir.Text)) { $d.SelectedPath = $ui.ExDir.Text }; if ($d.ShowDialog() -eq 'OK') { $ui.ExDir.Text = $d.SelectedPath } } finally { $d.Dispose() }
}

# -----------------------------------------------------------------
# Orphans
# -----------------------------------------------------------------
$script:OrBlocked = $false
function Update-Orphans {
    # Counts references from every kind of file, not just pipelines: data flows, other linked
    # services (Key Vault, for example), datasets, triggers and runtimes all keep things alive.
    $used = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    $unread = @()
    foreach ($r in $script:Index.Values) {
        if ($r.Error -and -not $r.Raw) { $unread += $r }
        foreach ($x in $r.Refs) {
            $k, $n = $x -split '\|', 2; $f = $script:RefFolder[$k]
            if (-not $f) { $f = 'Any' }   # an unknown kind of reference keeps anything with that name
            if ("$f|$n" -ne "$($r.Type)|$($r.Name)") { $null = $used.Add("$f|$n") }
        }
    }
    $free = { param($f, $n) -not $used.Contains("$f|$n") -and -not $used.Contains("Any|$n") }
    $rows = @(
        foreach ($t in (Get-Res 'trigger'))       { if (-not $t.Error -and @($t.Pipelines).Count -eq 0 -and (& $free 'trigger' $t.Name)) { @{ Folder = 'Triggers with no pipelines'; Name = $t.Name; Sub = $script:TypeNames[$t.TriggerType]; State = $t.RuntimeState; Tag = $t } } }
        foreach ($d in (Get-Res 'dataset'))       { if (& $free 'dataset' $d.Name) { @{ Folder = 'Unused datasets'; Name = $d.Name; Sub = $d.LinkedService; Tag = $d } } }
        foreach ($l in (Get-Res 'linkedService')) { if (& $free 'linkedService' $l.Name) { @{ Folder = 'Unused linked services'; Name = $l.Name; Sub = [AdfTool.Json]::Text($l.Json, 'properties.type'); Tag = $l } } }
    )
    Set-Picker 'Or' $rows -Fresh   # ticks are not carried over: a dataset and a linked service can share a name
    $script:OrBlocked = $unread.Count -gt 0
    Show-If 'OrWarn' $script:OrBlocked
    if ($script:OrBlocked) { $ui.OrWarnText.Text = "Deleting is turned off. $(Get-Plural $unread.Count 'file') could not be downloaded, and one of them might use something listed here. Load again to fix this." }
    $ui.BtnOrphan.IsEnabled = -not $script:OrBlocked
}
function Submit-Orphans {
    if ($script:OrBlocked) { return }
    $sel = @($script:Pick['Or'].Checked() | ForEach-Object { $_.Tag })
    if ($sel.Count -eq 0) { $null = Show-Message 'Nothing selected' 'Select at least one item to delete.'; return }
    $c = @(foreach ($r in $sel) { New-Change 'delete' $r -Note 'Nothing in this branch refers to it. You can only get it back from Git history.' })
    $null = Submit-Changes "Delete $(Get-Plural $c.Count 'unused file')" "ADF Bulk Action: delete $(Get-Plural $c.Count 'orphaned resource')" $c
}

# -----------------------------------------------------------------
# Annotations, concurrency
# -----------------------------------------------------------------
function Submit-Annotations {
    $lines = @($ui.AnText.Text -split "`r?`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ } | Select-Object -Unique)
    $mode = $(if ($ui.AnAdd.IsChecked) { 'Add' } elseif ($ui.AnDel.IsChecked) { 'Remove' } else { 'Replace' })
    $sel = @(@($script:Pick['AnPl'].Checked()) + @($script:Pick['AnTr'].Checked()) | ForEach-Object { $_.Tag })
    if ($sel.Count -eq 0) { $null = Show-Message 'Nothing selected' 'Select at least one pipeline or trigger.'; return }
    if ($lines.Count -eq 0 -and $mode -ne 'Replace') { $null = Show-Message 'Enter an annotation' 'Type at least one annotation.'; return }
    $bad = @($sel | Where-Object { $_.Error })
    $c = @(foreach ($r in $sel) {
        if ($r.Error) { continue }
        $j = Copy-Json $r; $p = [AdfTool.Json]::Get($j, 'properties'); $old = @([AdfTool.Json]::Get($p, 'annotations') | Where-Object { $null -ne $_ })
        $new = switch ($mode) { 'Add' { @($old) + @($lines | Where-Object { $old -notcontains $_ }) } 'Remove' { @($old | Where-Object { $lines -notcontains $_ }) } 'Replace' { @($lines) } }
        $new = @($new)
        if ($null -eq [AdfTool.Json]::Get($p, 'annotations') -and $new.Count -eq 0) { continue }
        [AdfTool.Json]::Set($p, 'annotations', [object[]]$new); New-Change 'edit' $r -Json $j
    })
    $c = @($c | Where-Object { $_ })
    $what = $(if ($lines.Count) { $lines -join ', ' } else { 'none' })
    $null = Submit-Changes "$mode annotations on $(Get-Plural $c.Count 'file')" "ADF Bulk Action: $($mode.ToLower()) annotations ($what) on $(Get-Plural $c.Count 'resource')" $c (Get-Skipped $bad)
}
function Submit-Concurrency {
    $script:Problems.Clear()
    $sel = @($script:Pick['Co'].Checked() | ForEach-Object { $_.Tag }); $dc = [bool]$ui.CoDoConc.IsChecked; $dt = [bool]$ui.CoDoTime.IsChecked
    if ($sel.Count -eq 0) { $script:Problems.Add('Select at least one pipeline.') }
    if (-not $dc -and -not $dt) { $script:Problems.Add('Turn on concurrency, activity timeout, or both.') }
    $what = @(); $conc = 0; $time = ''
    if ($dc) { $conc = Read-Int 'CoConc' 'Concurrency' 1 50; $what += "concurrency $conc" }
    if ($dt) {
        $d = Read-Int 'CoDays' 'Days' 0 7; $h = Read-Int 'CoHours' 'Hours' 0 23; $m = Read-Int 'CoMins' 'Minutes' 0 59; $total = $d * 1440 + $h * 60 + $m
        if ($script:Problems.Count -eq 0 -and ($total -lt 10 -or $total -gt 10080)) { $script:Problems.Add('The timeout must be between 10 minutes and 7 days.') }
        $time = '{0}.{1:D2}:{2:D2}:00' -f $d, $h, $m; $what += "timeout $time"
    }
    if (-not (Test-Problems)) { return }
    $bad = @($sel | Where-Object { $_.Error })
    $c = @(foreach ($r in $sel) {
        if ($r.Error) { continue }
        $j = Copy-Json $r; $p = [AdfTool.Json]::Get($j, 'properties'); $note = ''
        if ($dc) { [AdfTool.Json]::Set($p, 'concurrency', $conc) }
        if ($dt) { $k = [AdfTool.Json]::SetTimeouts($p, $time); $note = "Timeout applies to $(Get-Plural $k 'activity' 'activities')." }
        New-Change 'edit' $r -Json $j -Note $note
    })
    $c = @($c | Where-Object { $_ })
    $null = Submit-Changes "Set $($what -join ' and ') on $(Get-Plural $c.Count 'pipeline')" "ADF Bulk Action: set $($what -join ' and ') on $(Get-Plural $c.Count 'pipeline')" $c (Get-Skipped $bad)
}

# -----------------------------------------------------------------
# Wire everything up
# -----------------------------------------------------------------
foreach ($i in 'Cr', 'Cl', 'Ms', 'MigDs', 'MigIr', 'ExPl', 'ExTr', 'ExDs', 'ExLs', 'ExDf', 'Or', 'AnPl', 'AnTr', 'Co') { New-Picker $i }
foreach ($i in 'EdTrig', 'ClTrig', 'MsHit') { New-Picker $i -Single }
foreach ($i in 'EdOn', 'EdOff') { New-Picker $i -Single -Multi }
foreach ($i in 'Cr', 'Cl', 'MigDs', 'MigIr', 'ExPl', 'ExTr', 'ExDs', 'ExLs', 'ExDf', 'Or', 'AnPl', 'AnTr', 'Co') { $script:Handlers["$i.Changed"] = { Update-Notes } }
$script:Handlers['Ms.Changed'] = { Update-MassList }

function Show-Page {
    param([string]$Name)
    $script:Page = $Name
    foreach ($n in 'Connect', 'Edit', 'Create', 'Clone', 'Mass', 'MigDs', 'MigIr', 'Export', 'Orphan', 'Annot', 'Conc') { Show-If "Pg$n" ($n -eq $Name) }
}
foreach ($n in 'Connect', 'Edit', 'Create', 'Clone', 'Mass', 'MigDs', 'MigIr', 'Export', 'Orphan', 'Annot', 'Conc') { $ui["Nav$n"].Add_Checked({ param($s, $e) Show-Page ($s.Name -replace '^Nav', '') }) }

On-Click 'BtnSignIn'     { Invoke-SignIn }
On-Click 'BtnBrowser'    { Invoke-SignIn -Browser }
On-Click 'BtnLoad'       { Read-Resources }
On-Click 'BtnClearCache' {
    if (-not (Show-Message 'Clear the cache?' 'This deletes the saved copies on this PC. The next load downloads every file again. Nothing in Git changes.' 'Clear cache' 'Cancel')) { return }
    if (Test-Path -LiteralPath $script:CacheDir) { Remove-Item -LiteralPath $script:CacheDir -Recurse -Force }
    Write-Log 'Cache cleared.' 'SUCCESS'; Show-Toast 'Cache cleared.'
}
On-Pick 'CmbOrg'     { if ($ui.CmbOrg.SelectedItem -and [string]$ui.CmbOrg.SelectedItem -ne $script:LoadedOrg) { Read-Projects ([string]$ui.CmbOrg.SelectedItem) } }
On-Pick 'CmbProject' { if ($ui.CmbProject.SelectedItem) { Read-Repos } }
On-Pick 'CmbRepo'    { if ($ui.CmbRepo.SelectedItem) { Read-Branches } }
On-Pick 'CmbBranch'  { Clear-Loaded }
# A typed organization is used when you press Enter or leave the box, and only if it changed.
$script:Handlers['OrgTyped'] = { $o = $ui.CmbOrg.Text.Trim(); if ($o -and $script:Context -and $o -ne $script:LoadedOrg) { Read-Projects $o } }
$ui.CmbOrg.Add_LostKeyboardFocus({ param($s, $e) if (-not $script:Busy -and -not $script:Quiet -and -not $s.IsKeyboardFocusWithin -and -not $s.IsDropDownOpen) { Invoke-Handler 'OrgTyped' $s $e } })
$ui.CmbOrg.Add_KeyDown({ param($s, $e) if ($e.Key -eq 'Return' -and -not $script:Busy) { Invoke-Handler 'OrgTyped' $s $e } })

On-Pick  'EdTrigList' { Read-EditTrigger }
On-Click 'BtnAddPl'   { Move-Pipelines }
On-Click 'BtnRemPl'   { Move-Pipelines -Off }
$ui.EdOffList.Add_MouseDoubleClick({ Move-Pipelines })
$ui.EdOnList.Add_MouseDoubleClick({ Move-Pipelines -Off })
On-Click 'BtnEdit'    { Submit-Edit }
On-Click 'BtnDelTrig' { Submit-DeleteTrigger }

$ui.ScFreq.ItemsSource = [string[]]@('Minute', 'Hour', 'Day', 'Week', 'Month'); $ui.TwFreq.ItemsSource = [string[]]@('Minute', 'Hour', 'Month')
$ui.ScTz.ItemsSource = [string[]]@('UTC', 'Eastern Standard Time', 'Central Standard Time', 'Mountain Standard Time', 'Pacific Standard Time', 'GMT Standard Time', 'W. Europe Standard Time')
On-Pick  'CrLoad' { Read-CreateBase }
On-Pick  'ScFreq' { Update-CreateForm }
foreach ($n in 'CrSched', 'CrTumb', 'CrBlob') { On-Tick $n { Update-CreateForm } }
foreach ($n in 'CrName', 'ScInt', 'ScStart', 'ScEnd', 'ScHours', 'ScMins', 'TwInt', 'TwStart', 'TwDelay', 'TwConc', 'TwRetry', 'TwWait', 'BlScope', 'BlBegin', 'BlEnd', 'ClStart', 'CoConc', 'CoDays', 'CoHours', 'CoMins') {
    $ui[$n].Add_TextChanged({ param($s, $e) $s.ClearValue([System.Windows.Controls.Control]::BorderBrushProperty) })
}
On-Click 'BtnCreate' { Submit-Create }

$ui.ClWhen.ItemsSource = [string[]]$script:ClWhen; $ui.ClWhen.SelectedIndex = 0; $ui.ClStart.Text = [DateTime]::Now.ToString('yyyy-MM-dd HH:mm:ss', [Globalization.CultureInfo]::InvariantCulture)
On-Pick  'ClTrigList' { Update-CloneInfo -NewSource }
On-Pick  'ClWhen'     { Update-CloneInfo }
$ui.ClStart.Add_TextChanged({ if (-not $script:Quiet) { Update-CloneInfo } })
On-Click 'BtnClone'   { Submit-Clone }

On-Tick  'MsStart'    { Update-MassList }
On-Tick  'MsStop'     { Update-MassList }
On-Click 'BtnMass'    { Submit-Mass }
On-Click 'BtnHistory' { Show-History }
$ui.HsList.Add_SelectionChanged({ $ui.HsUse.IsEnabled = $null -ne $ui.HsList.SelectedItem })
$ui.HsList.Add_MouseDoubleClick({ if ($ui.HsList.SelectedItem) { Close-Overlay $true } })
$ui.HsUse.Add_Click({ Close-Overlay $true }); $ui.HsClose.Add_Click({ Close-Overlay $false })

On-Pick  'MigDsFrom' { Update-MigDs }
On-Pick  'MigIrFrom' { Update-MigIr }
On-Click 'BtnMigDs'  { Submit-Migration 'MigDs' }
On-Click 'BtnMigIr'  { Submit-Migration 'MigIr' }

foreach ($n in 'Pl', 'Tr', 'Ds', 'Ls', 'Df') { On-Tick "ExTab$n" { param($s, $e) foreach ($k in 'Pl', 'Tr', 'Ds', 'Ls', 'Df') { Show-If "Ex${k}Card" ($s.Name -eq "ExTab$k") } } }
foreach ($k in 'Tr', 'Ds', 'Ls', 'Df') { Show-If "Ex${k}Card" $false }
On-Click 'BtnBrowse' { Select-ExportDir }
On-Click 'BtnExport' { Invoke-Export }
On-Click 'BtnOrphan' { Submit-Orphans }

$script:Handlers['AnMode'] = { $ui.AnHint.Text = $(if ($ui.AnAdd.IsChecked) { 'Keeps the annotations that are already there.' } elseif ($ui.AnDel.IsChecked) { 'Removes only the ones you type.' } else { 'Removes everything that is there now. Leave the box empty to clear all annotations.' }) }
foreach ($n in 'AnAdd', 'AnDel', 'AnSet') { On-Tick $n { Invoke-Handler 'AnMode' } }
Invoke-Handler 'AnMode'
On-Click 'BtnAnnot'  { Submit-Annotations }
On-Tick  'CoDoConc'  { $ui.CoConc.IsEnabled = [bool]$ui.CoDoConc.IsChecked }
On-Tick  'CoDoTime'  { foreach ($n in 'CoDays', 'CoHours', 'CoMins') { $ui[$n].IsEnabled = [bool]$ui.CoDoTime.IsChecked } }
On-Click 'BtnConc'   { Submit-Concurrency }

$ui.RvFiles.Add_SelectionChanged({ $c = $ui.RvFiles.SelectedItem; if ($c) { $ui.RvPath.Text = $c.Path; $ui.RvNote.Text = $c.Note; Show-If 'RvNote' ([bool]$c.Note); $ui.RvDiff.ItemsSource = $c.Diff.Lines; if ($c.Diff.Lines.Count) { $ui.RvDiff.ScrollIntoView($c.Diff.Lines[0]) } } })
$ui.RvOk.Add_Click({ Close-Overlay $true }); $ui.RvCancel.Add_Click({ Close-Overlay $false })
$ui.DgOk.Add_Click({ Close-Overlay $true }); $ui.DgCancel.Add_Click({ Close-Overlay $false })
foreach ($n in 'Review', 'Hist', 'Dlg') { [System.Windows.Input.KeyboardNavigation]::SetTabNavigation($ui[$n], 'Cycle') }

$ui.BtnTheme.Add_Click({ Set-Theme $(if ($script:Settings.Theme -eq 'Dark') { 'Light' } else { 'Dark' }) })
$ui.BtnLog.Add_Click({ Show-If 'LogBox' ($ui.LogBox.Visibility -ne 'Visible'); if ($script:LogRows.Count) { $ui.LogList.ScrollIntoView($script:LogRows[$script:LogRows.Count - 1]) } })
$ui.BtnLogDir.Add_Click({ try { Start-Process -FilePath 'explorer.exe' -ArgumentList "`"$($script:LogDir)`"" } catch { } })
$ui.BtnLogCopy.Add_Click({ try { [System.Windows.Clipboard]::SetText((($script:LogRows | ForEach-Object { "$($_.Time)  $($_.Level)  $($_.Text)" }) -join "`r`n")); Show-Toast 'Log copied.' } catch { Show-Toast 'The clipboard is in use. Try again.' } })
$ui.BtnCancelJob.Add_Click({ Stop-Job2 })
function Stop-Job2 { $j = $script:Job; if ($j -and $j.CanCancel) { $j.Cancel = $true; $j.Text = 'Cancelling'; if ($j.ContainsKey('UseBrowser') -and $script:JobShell) { $null = $script:JobShell.BeginStop($null, $null) } } }

$window.Add_PreviewKeyDown({
    param($s, $e)
    if ($script:Overlays.Count) {
        if ($e.Key -eq 'Escape') { Close-Overlay $false; $e.Handled = $true }
        return
    }
    if ($e.Key -eq 'F5' -and -not $script:Busy -and $ui.BtnLoad.IsEnabled) { Invoke-Handler 'BtnLoad'; $e.Handled = $true }
    if ($e.Key -eq 'F' -and [System.Windows.Input.Keyboard]::Modifiers -eq 'Control') {
        $id = @{ Edit = 'EdTrig'; Create = 'Cr'; Clone = 'Cl'; Mass = 'Ms'; MigDs = 'MigDs'; MigIr = 'MigIr'; Orphan = 'Or'; Annot = 'AnPl'; Conc = 'Co' }[$script:Page]
        if ($script:Page -eq 'Export') { foreach ($k in 'Pl', 'Tr', 'Ds', 'Ls', 'Df') { if ($ui["ExTab$k"].IsChecked) { $id = "Ex$k" } } }
        if ($id) { $null = $ui["${id}Search"].Focus(); $ui["${id}Search"].SelectAll(); $e.Handled = $true }
    }
})
$window.Add_SourceInitialized({ Set-Theme $script:Settings.Theme })
$window.Add_Closing({
    param($s, $e)
    if ($script:Busy) {
        $e.Cancel = $true
        if ($script:Job.CanCancel) { Stop-Job2; Show-Toast 'Cancelling. Close the window again in a moment.' } else { Show-Toast 'Still working. Close the window when this finishes.' }
        return
    }
    foreach ($o in $script:Overlays) { $o.Ok = $false; $o.Frame.Continue = $false }
    $script:Settings.Max = $window.WindowState -eq 'Maximized'
    if ($window.WindowState -eq 'Normal') { $script:Settings.Width = [int]$window.ActualWidth; $script:Settings.Height = [int]$window.ActualHeight }
    Save-Settings
})
# Anything that still slips through is shown, not swallowed.
$window.Dispatcher.Add_UnhandledException({ param($s, $e) $e.Handled = $true; Write-Log "Unexpected error: $(Get-InnerMessage $e.Exception)" 'ERROR'; try { $null = Show-Message 'Something went wrong' (Get-InnerMessage $e.Exception) } catch { } })

$script:Handlers['Start'] = {
    Write-Log "ADF Bulk Action started on PowerShell $($PSVersionTable.PSVersion). Log: $($script:LogFile)"
    $ui.StText.Text = 'Loading the Azure module'
    $window.Dispatcher.Invoke([Action] { }, [System.Windows.Threading.DispatcherPriority]::Background)
    try { Import-Module Az.Accounts -ErrorAction Stop -WarningAction SilentlyContinue; Write-Log "Az.Accounts $((Get-Module Az.Accounts).Version)" 'DEBUG' }
    catch {
        Write-ErrorLog $_ 'Loading Az.Accounts'; $ui.BtnSignIn.IsEnabled = $false; $ui.BtnBrowser.IsEnabled = $false; $ui.StText.Text = 'Az.Accounts is missing'
        $null = Show-Message 'The Az.Accounts module is missing' "Run this once in PowerShell, then start the tool again:`n`nInstall-Module Az.Accounts -Scope CurrentUser`n`n$(Get-InnerMessage $_.Exception)"; return
    }
    $ui.StText.Text = 'Ready'
    $null = Invoke-SilentSignIn
}
$window.Add_ContentRendered({ if (-not $script:Started) { $script:Started = $true; Invoke-Handler 'Start' } })
$script:Started = $false

# Keep the last 30 log folders.
try { Get-ChildItem -LiteralPath $script:LogRoot -Directory | Where-Object { $_.Name -match '^\d{8}_\d{6}$' } | Sort-Object Name -Descending | Select-Object -Skip 30 | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue } catch { }

Read-Settings
if (-not $script:Themes.ContainsKey([string]$script:Settings.Theme)) {
    $light = 1; try { $light = (Get-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize' -ErrorAction Stop).AppsUseLightTheme } catch { }
    $script:Settings.Theme = $(if ($light -eq 0) { 'Dark' } else { 'Light' })
}
$area = [System.Windows.SystemParameters]::WorkArea
if ([int]$script:Settings.Width -ge 1020)  { $window.Width  = [Math]::Min([int]$script:Settings.Width, $area.Width) } else { $window.Width = [Math]::Min($window.Width, $area.Width) }
if ([int]$script:Settings.Height -ge 640) { $window.Height = [Math]::Min([int]$script:Settings.Height, $area.Height) } else { $window.Height = [Math]::Min($window.Height, $area.Height) }
if ($script:Settings.Max -eq $true) { $window.WindowState = 'Maximized' }
$ui.ExDir.Text = [string]$script:Settings.ExportDir
Set-Theme $script:Settings.Theme
Reset-CreateForm
foreach ($i in $script:Pick.Keys) { Update-PickerHead $i }
Update-EditLists; Update-CloneInfo; Update-MassList; Update-Notes; Update-Controls
$ui.NavConnect.IsChecked = $true
Show-Page 'Connect'
$null = $window.ShowDialog()
Write-Log 'Closed.'
