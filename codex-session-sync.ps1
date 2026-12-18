<#
.SYNOPSIS
  Codex 本地对话（session）选择性导出 / 导入工具，支持图形界面与命令行。

.DESCRIPTION
  不带 -Mode（或 -Mode Gui）运行时打开图形界面；
  -Mode Export / -Mode Import 用于命令行与自动化。
  新版 Codex 对话从 state_5.sqlite / thread_history_1.sqlite 按 thread 增量迁移，
  同时兼容旧式 rollout JSONL。VS Code 对话及 subagent / Guardian 内部线程固定排除。
  所有写出的 jsonl / json 文件均为 UTF-8（无 BOM）。

.EXAMPLE
  .\codex-session-sync.ps1
  打开图形界面。

.EXAMPLE
  .\codex-session-sync.ps1 -Mode Export -TargetDir D:\CodexBackup
  弹出列表窗口多选后导出。

.EXAMPLE
  .\codex-session-sync.ps1 -Mode Export -Match 周报 -TargetDir D:\CodexBackup
  按会话名称关键词导出（不弹窗口）。

.EXAMPLE
  .\codex-session-sync.ps1 -Mode Import -PackageDir D:\CodexBackup\DTEN-RICHARD_20261217_120500
  增量导入备份包中的选定对话，并合并 session_index.jsonl。
#>
[CmdletBinding()]
param(
    [ValidateSet("Gui", "Export", "Import")]
    [string]$Mode = "Gui",

    # Export：导出包存放的父目录
    [string]$TargetDir = (Join-Path ([Environment]::GetFolderPath('Desktop')) 'CodexExports'),

    # Import：具体的导出包目录（包含 manifest.json）
    [string]$PackageDir,

    # Export：按会话 ID 导出（可用逗号分隔多个）
    [string[]]$Ids,

    # Export：按会话名称关键词导出（不区分大小写）
    [string]$Match,

    # Export：同时列出 archived_sessions 中的已归档会话
    [switch]$IncludeArchived,

    # Import：目标已存在但内容不同时，备份旧文件后覆盖
    [switch]$Force,

    # Import：检测到 Codex 正在运行时不再询问
    [switch]$Yes,

    # 自定义 CODEX_HOME，默认读取环境变量或 %USERPROFILE%\.codex
    [string]$CodexHome = $(if ($env:CODEX_HOME) { $env:CODEX_HOME } else { Join-Path $env:USERPROFILE ".codex" })
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$script:Utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$script:SessionRoots = @('sessions', 'archived_sessions')
$script:DefaultLog = { param($m) Write-Host $m }
$script:StateDbName = 'state_5.sqlite'
$script:HistoryDbName = 'thread_history_1.sqlite'
$script:SqliteReadSnapshots = @{}
$script:ZstdLibraryPath = $null
$script:StateDbTables = @(
    'projects', 'project_roots', 'thread_sections', 'threads', 'thread_attachments',
    'thread_dynamic_tools', 'thread_read_receipts', 'thread_spawn_edges', 'session_model_ids'
)
$script:HistoryDbTables = @(
    'thread_history_projection_state', 'thread_items', 'thread_realtime_items', 'thread_turns'
)

# Windows 自带 winsqlite3.dll；用很薄的 P/Invoke 包装访问 Codex SQLite，保持零外部依赖。
$script:SqliteNativeSource = @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;

public static class CodexSyncSqlite
{
    private const int SQLITE_OK = 0;
    private const int SQLITE_ROW = 100;
    private const int SQLITE_DONE = 101;
    private const int SQLITE_INTEGER = 1;
    private const int SQLITE_FLOAT = 2;
    private const int SQLITE_TEXT = 3;
    private const int SQLITE_BLOB = 4;
    private const int SQLITE_NULL = 5;
    private const int SQLITE_OPEN_READONLY = 0x00000001;
    private const int SQLITE_OPEN_READWRITE = 0x00000002;
    private const int SQLITE_OPEN_URI = 0x00000040;
    private static readonly IntPtr SQLITE_TRANSIENT = new IntPtr(-1);

    [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
    private static extern int sqlite3_open_v2(byte[] filename, out IntPtr db, int flags, IntPtr vfs);
    [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
    private static extern int sqlite3_close_v2(IntPtr db);
    [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
    private static extern IntPtr sqlite3_errmsg(IntPtr db);
    [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
    private static extern int sqlite3_prepare_v2(IntPtr db, byte[] sql, int bytes, out IntPtr stmt, IntPtr tail);
    [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
    private static extern int sqlite3_step(IntPtr stmt);
    [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
    private static extern int sqlite3_finalize(IntPtr stmt);
    [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
    private static extern int sqlite3_column_count(IntPtr stmt);
    [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
    private static extern IntPtr sqlite3_column_name(IntPtr stmt, int index);
    [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
    private static extern int sqlite3_column_type(IntPtr stmt, int index);
    [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
    private static extern long sqlite3_column_int64(IntPtr stmt, int index);
    [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
    private static extern double sqlite3_column_double(IntPtr stmt, int index);
    [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
    private static extern IntPtr sqlite3_column_text(IntPtr stmt, int index);
    [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
    private static extern IntPtr sqlite3_column_blob(IntPtr stmt, int index);
    [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
    private static extern int sqlite3_column_bytes(IntPtr stmt, int index);
    [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
    private static extern int sqlite3_bind_parameter_count(IntPtr stmt);
    [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
    private static extern int sqlite3_bind_null(IntPtr stmt, int index);
    [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
    private static extern int sqlite3_bind_int64(IntPtr stmt, int index, long value);
    [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
    private static extern int sqlite3_bind_double(IntPtr stmt, int index, double value);
    [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
    private static extern int sqlite3_bind_text(IntPtr stmt, int index, byte[] value, int bytes, IntPtr destructor);
    [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
    private static extern int sqlite3_bind_blob(IntPtr stmt, int index, byte[] value, int bytes, IntPtr destructor);
    [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
    private static extern int sqlite3_changes(IntPtr db);

    private static byte[] Utf8(string value)
    {
        byte[] body = Encoding.UTF8.GetBytes(value);
        byte[] result = new byte[body.Length + 1];
        Buffer.BlockCopy(body, 0, result, 0, body.Length);
        return result;
    }

    private static string PtrUtf8(IntPtr value, int length)
    {
        if (value == IntPtr.Zero) return null;
        if (length < 0)
        {
            length = 0;
            while (Marshal.ReadByte(value, length) != 0) length++;
        }
        byte[] bytes = new byte[length];
        if (length > 0) Marshal.Copy(value, bytes, 0, length);
        return Encoding.UTF8.GetString(bytes);
    }

    private static IntPtr Open(string path, bool write)
    {
        IntPtr db;
        int rc = sqlite3_open_v2(Utf8(path), out db, write ? SQLITE_OPEN_READWRITE : SQLITE_OPEN_READONLY, IntPtr.Zero);
        // A stopped WAL-mode database may need to create -shm even for a read. In a read-only
        // CODEX_HOME, retry as immutable after the WAL has already been checkpointed/removed.
        if (rc != SQLITE_OK && !write)
        {
            if (db != IntPtr.Zero) sqlite3_close_v2(db);
            db = IntPtr.Zero;
            string uri = "file:" + path.Replace('\\', '/') + "?mode=ro&immutable=1";
            rc = sqlite3_open_v2(Utf8(uri), out db, SQLITE_OPEN_READONLY | SQLITE_OPEN_URI, IntPtr.Zero);
        }
        if (rc != SQLITE_OK)
        {
            string message = db == IntPtr.Zero ? "cannot open database" : PtrUtf8(sqlite3_errmsg(db), -1);
            if (db != IntPtr.Zero) sqlite3_close_v2(db);
            throw new InvalidOperationException(message + " [" + path + "]");
        }
        return db;
    }

    private static void Bind(IntPtr db, IntPtr stmt, object[] values)
    {
        int expected = sqlite3_bind_parameter_count(stmt);
        int actual = values == null ? 0 : values.Length;
        if (expected != actual) throw new ArgumentException("SQL parameter count mismatch");
        for (int i = 0; i < actual; i++)
        {
            object value = values[i];
            int rc;
            if (value == null || value == DBNull.Value) rc = sqlite3_bind_null(stmt, i + 1);
            else if (value is byte[])
            {
                byte[] bytes = (byte[])value;
                rc = sqlite3_bind_blob(stmt, i + 1, bytes, bytes.Length, SQLITE_TRANSIENT);
            }
            else if (value is bool || value is byte || value is sbyte || value is short || value is ushort ||
                     value is int || value is uint || value is long)
                rc = sqlite3_bind_int64(stmt, i + 1, Convert.ToInt64(value));
            else if (value is float || value is double || value is decimal)
                rc = sqlite3_bind_double(stmt, i + 1, Convert.ToDouble(value));
            else
            {
                byte[] bytes = Encoding.UTF8.GetBytes(Convert.ToString(value));
                rc = sqlite3_bind_text(stmt, i + 1, bytes, bytes.Length, SQLITE_TRANSIENT);
            }
            if (rc != SQLITE_OK) throw new InvalidOperationException(PtrUtf8(sqlite3_errmsg(db), -1));
        }
    }

    public static List<Dictionary<string, object>> Query(string path, string sql, object[] values)
    {
        IntPtr db = Open(path, false);
        IntPtr stmt = IntPtr.Zero;
        try
        {
            int rc = sqlite3_prepare_v2(db, Utf8(sql), -1, out stmt, IntPtr.Zero);
            if (rc != SQLITE_OK) throw new InvalidOperationException(PtrUtf8(sqlite3_errmsg(db), -1));
            Bind(db, stmt, values);
            var rows = new List<Dictionary<string, object>>();
            while ((rc = sqlite3_step(stmt)) == SQLITE_ROW)
            {
                int count = sqlite3_column_count(stmt);
                var row = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < count; i++)
                {
                    string name = PtrUtf8(sqlite3_column_name(stmt, i), -1);
                    int type = sqlite3_column_type(stmt, i);
                    object value;
                    if (type == SQLITE_NULL) value = null;
                    else if (type == SQLITE_INTEGER) value = sqlite3_column_int64(stmt, i);
                    else if (type == SQLITE_FLOAT) value = sqlite3_column_double(stmt, i);
                    else if (type == SQLITE_BLOB)
                    {
                        int length = sqlite3_column_bytes(stmt, i);
                        byte[] bytes = new byte[length];
                        if (length > 0) Marshal.Copy(sqlite3_column_blob(stmt, i), bytes, 0, length);
                        value = bytes;
                    }
                    else value = PtrUtf8(sqlite3_column_text(stmt, i), sqlite3_column_bytes(stmt, i));
                    row[name] = value;
                }
                rows.Add(row);
            }
            if (rc != SQLITE_DONE) throw new InvalidOperationException(PtrUtf8(sqlite3_errmsg(db), -1));
            return rows;
        }
        finally
        {
            if (stmt != IntPtr.Zero) sqlite3_finalize(stmt);
            sqlite3_close_v2(db);
        }
    }

    public static int Execute(string path, string sql, object[] values)
    {
        IntPtr db = Open(path, true);
        try
        {
            ExecuteOne(db, sql, values);
            return sqlite3_changes(db);
        }
        finally
        {
            sqlite3_close_v2(db);
        }
    }

    private static void ExecuteOne(IntPtr db, string sql, object[] values)
    {
        IntPtr stmt = IntPtr.Zero;
        try
        {
            int rc = sqlite3_prepare_v2(db, Utf8(sql), -1, out stmt, IntPtr.Zero);
            if (rc != SQLITE_OK) throw new InvalidOperationException(PtrUtf8(sqlite3_errmsg(db), -1));
            Bind(db, stmt, values);
            rc = sqlite3_step(stmt);
            if (rc != SQLITE_DONE && rc != SQLITE_ROW) throw new InvalidOperationException(PtrUtf8(sqlite3_errmsg(db), -1));
        }
        finally
        {
            if (stmt != IntPtr.Zero) sqlite3_finalize(stmt);
        }
    }

    public static int ExecuteBatch(string path, string[] sql, object[][] values)
    {
        if (sql == null || values == null || sql.Length != values.Length)
            throw new ArgumentException("SQL batch length mismatch");
        IntPtr db = Open(path, true);
        int changes = 0;
        try
        {
            ExecuteOne(db, "PRAGMA foreign_keys = ON", new object[0]);
            ExecuteOne(db, "BEGIN IMMEDIATE", new object[0]);
            try
            {
                for (int i = 0; i < sql.Length; i++)
                {
                    ExecuteOne(db, sql[i], values[i]);
                    changes += sqlite3_changes(db);
                }
                ExecuteOne(db, "COMMIT", new object[0]);
                return changes;
            }
            catch
            {
                try { ExecuteOne(db, "ROLLBACK", new object[0]); } catch { }
                throw;
            }
        }
        finally
        {
            sqlite3_close_v2(db);
        }
    }
}
'@

$script:ZstdNativeSource = @'
using System;
using System.IO;
using System.Runtime.InteropServices;

public static class CodexSyncZstd
{
    private const ulong CONTENT_SIZE_ERROR = ulong.MaxValue;
    private const ulong CONTENT_SIZE_UNKNOWN = ulong.MaxValue - 1;

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern IntPtr LoadLibrary(string path);
    [DllImport("kernel32.dll", CharSet = CharSet.Ansi, SetLastError = true)]
    private static extern IntPtr GetProcAddress(IntPtr module, string name);
    [DllImport("kernel32.dll")]
    private static extern bool FreeLibrary(IntPtr module);

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    private delegate ulong GetFrameContentSizeDelegate(IntPtr source, UIntPtr sourceSize);
    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    private delegate ulong DecompressBoundDelegate(IntPtr source, UIntPtr sourceSize);
    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    private delegate UIntPtr DecompressDelegate(IntPtr destination, UIntPtr capacity, IntPtr source, UIntPtr sourceSize);
    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    private delegate uint IsErrorDelegate(UIntPtr code);
    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    private delegate IntPtr GetErrorNameDelegate(UIntPtr code);

    private static T Function<T>(IntPtr module, string name) where T : class
    {
        IntPtr pointer = GetProcAddress(module, name);
        if (pointer == IntPtr.Zero) throw new InvalidOperationException("libzstd is missing " + name);
        return Marshal.GetDelegateForFunctionPointer(pointer, typeof(T)) as T;
    }

    public static void DecompressFile(string libraryPath, string inputPath, string outputPath)
    {
        IntPtr module = LoadLibrary(libraryPath);
        if (module == IntPtr.Zero) throw new InvalidOperationException("Unable to load libzstd: " + libraryPath);
        IntPtr sourcePointer = IntPtr.Zero;
        IntPtr destinationPointer = IntPtr.Zero;
        try
        {
            byte[] source = File.ReadAllBytes(inputPath);
            sourcePointer = Marshal.AllocHGlobal(source.Length);
            Marshal.Copy(source, 0, sourcePointer, source.Length);
            var getSize = Function<GetFrameContentSizeDelegate>(module, "ZSTD_getFrameContentSize");
            var bound = Function<DecompressBoundDelegate>(module, "ZSTD_decompressBound");
            var decompress = Function<DecompressDelegate>(module, "ZSTD_decompress");
            var isError = Function<IsErrorDelegate>(module, "ZSTD_isError");
            var errorName = Function<GetErrorNameDelegate>(module, "ZSTD_getErrorName");

            ulong size = getSize(sourcePointer, new UIntPtr((uint)source.Length));
            if (size == CONTENT_SIZE_ERROR) throw new InvalidDataException("Invalid Zstandard frame: " + inputPath);
            if (size == CONTENT_SIZE_UNKNOWN) size = bound(sourcePointer, new UIntPtr((uint)source.Length));
            if (size == 0 || size > int.MaxValue) throw new InvalidDataException("Unsupported decompressed size: " + size);
            destinationPointer = Marshal.AllocHGlobal((int)size);
            UIntPtr result = decompress(destinationPointer, new UIntPtr(size), sourcePointer, new UIntPtr((uint)source.Length));
            if (isError(result) != 0)
                throw new InvalidDataException(Marshal.PtrToStringAnsi(errorName(result)));
            ulong actual = result.ToUInt64();
            if (actual > int.MaxValue) throw new InvalidDataException("Decompressed output is too large");
            byte[] output = new byte[(int)actual];
            Marshal.Copy(destinationPointer, output, 0, output.Length);
            File.WriteAllBytes(outputPath, output);
        }
        finally
        {
            if (destinationPointer != IntPtr.Zero) Marshal.FreeHGlobal(destinationPointer);
            if (sourcePointer != IntPtr.Zero) Marshal.FreeHGlobal(sourcePointer);
            FreeLibrary(module);
        }
    }
}
'@

# ---------------------------------------------------------------------------
# 通用工具函数
# ---------------------------------------------------------------------------

function Get-FullPath([string]$Path) {
    return $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
}

function Get-ComparablePath([string]$Path) {
    if (-not $Path) { return '' }
    $value = $Path
    if ($value.StartsWith('\\?\UNC\', [StringComparison]::OrdinalIgnoreCase)) {
        $value = '\\' + $value.Substring(8)
    } elseif ($value.StartsWith('\\?\', [StringComparison]::OrdinalIgnoreCase)) {
        $value = $value.Substring(4)
    }
    try { return ([IO.Path]::GetFullPath($value)).TrimEnd('\') }
    catch { return $value.TrimEnd('\') }
}

function Test-SamePath([string]$A, [string]$B) {
    return [string]::Equals((Get-ComparablePath $A), (Get-ComparablePath $B), [StringComparison]::OrdinalIgnoreCase)
}

function Get-RolloutPackageLocation([string]$CodexHome, [string]$StoredPath, [bool]$Archived, [string]$BackupFileName) {
    $normal = Get-ComparablePath $StoredPath
    foreach ($root in $script:SessionRoots) {
        $rootPath = Get-ComparablePath (Join-Path $CodexHome $root)
        $prefix = $rootPath.TrimEnd('\') + '\'
        if ($normal.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase)) {
            $rel = $normal.Substring($prefix.Length)
            if ($rel -and -not [IO.Path]::IsPathRooted($rel) -and $rel -notmatch '(^|[\\/])\.\.([\\/]|$)' -and $rel -match '\.jsonl$') {
                return [PSCustomObject]@{ Root = $root; RelPath = $rel }
            }
        }
    }

    # 兼容数据库中仍保存另一台电脑 CODEX_HOME 的绝对路径。
    if ($normal -match '(?i)[\\/](sessions|archived_sessions)[\\/](.+\.jsonl)$') {
        $root = $Matches[1].ToLower()
        $rel = $Matches[2]
        if ($rel -and $rel -notmatch '(^|[\\/])\.\.([\\/]|$)') {
            return [PSCustomObject]@{ Root = $root; RelPath = $rel }
        }
    }

    # 最后根据 rollout 文件名中的日期恢复标准 sessions\YYYY\MM\DD 路径。
    $name = $BackupFileName -replace '\.(bak|zst)$', ''
    if ($name -notmatch '\.jsonl$') { return $null }
    if ($Archived) { return [PSCustomObject]@{ Root = 'archived_sessions'; RelPath = $name } }
    if ($name -match '^rollout-(\d{4})-(\d{2})-(\d{2})T') {
        return [PSCustomObject]@{ Root = 'sessions'; RelPath = (Join-Path (Join-Path (Join-Path $Matches[1] $Matches[2]) $Matches[3]) $name) }
    }
    return $null
}

function Write-Utf8Lines([string]$Path, [string[]]$Lines) {
    $text = if ($Lines -and $Lines.Count -gt 0) { ($Lines -join "`n") + "`n" } else { "" }
    [IO.File]::WriteAllText($Path, $text, $script:Utf8NoBom)
}

function Read-Utf8Lines([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path)) { return @() }
    $result = foreach ($l in [IO.File]::ReadAllLines($Path, [Text.Encoding]::UTF8)) {
        $t = $l.Trim([char]0xFEFF, [char]' ', [char]"`t", [char]"`r")
        if ($t) { $t }
    }
    return @($result)
}

function Get-SessionIdFromFile([string]$FileName) {
    if ($FileName -match '([0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12})\.jsonl$') {
        return $Matches[1].ToLower()
    }
    return ""
}

function Get-JsonProp($Obj, [string]$Name) {
    if ($null -ne $Obj -and $Obj.PSObject.Properties[$Name]) { return $Obj.$Name }
    return $null
}

function Initialize-SqliteNative {
    if (-not ('CodexSyncSqlite' -as [type])) {
        Add-Type -TypeDefinition $script:SqliteNativeSource
    }
}

function Get-ZstdLibraryPath {
    if ($script:ZstdLibraryPath -and (Test-Path -LiteralPath $script:ZstdLibraryPath)) { return $script:ZstdLibraryPath }
    $packages = @(Get-AppxPackage -ErrorAction SilentlyContinue | Where-Object { $_.Name -like 'OpenAI.CodexPrimaryRuntime*' } | Sort-Object Version -Descending)
    foreach ($package in $packages) {
        foreach ($rel in @('dependencies\native\git\ucrt64\bin\libzstd.dll', 'dependencies\native\poppler\Library\bin\libzstd.dll')) {
            $candidate = Join-Path $package.InstallLocation $rel
            if (Test-Path -LiteralPath $candidate) {
                $script:ZstdLibraryPath = $candidate
                return $candidate
            }
        }
    }
    throw '没有找到 Codex Runtime 自带的 libzstd.dll，无法恢复 .jsonl.zst rollout。'
}

function Expand-ZstdRollout([string]$Source, [string]$Destination) {
    if (-not ('CodexSyncZstd' -as [type])) { Add-Type -TypeDefinition $script:ZstdNativeSource }
    $library = Get-ZstdLibraryPath
    [CodexSyncZstd]::DecompressFile($library, (Get-FullPath $Source), (Get-FullPath $Destination))
}

function Invoke-SqliteQuery([string]$Path, [string]$Sql, [object[]]$Parameters = @()) {
    if (-not (Test-Path -LiteralPath $Path)) { throw "SQLite 数据库不存在: $Path" }
    Initialize-SqliteNative
    $fullPath = Get-FullPath $Path
    if ($script:SqliteReadSnapshots.ContainsKey($fullPath)) {
        return @([CodexSyncSqlite]::Query($script:SqliteReadSnapshots[$fullPath], $Sql, $Parameters))
    }
    try {
        return @([CodexSyncSqlite]::Query($fullPath, $Sql, $Parameters))
    } catch {
        # 某些 WAL-mode 数据库在只读 CODEX_HOME 中即使已停止也会尝试创建 -shm。
        # 复制数据库及现有 sidecar 到可写临时目录后只读查询，不触碰原库。
        $snapshotRoot = Join-Path ([IO.Path]::GetTempPath()) ('codex-session-sync-snapshot-' + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $snapshotRoot -Force | Out-Null
        $snapshotDb = Join-Path $snapshotRoot ([IO.Path]::GetFileName($fullPath))
        Copy-Item -LiteralPath $fullPath -Destination $snapshotDb
        foreach ($suffix in @('-wal', '-shm')) {
            if (Test-Path -LiteralPath ($fullPath + $suffix)) {
                Copy-Item -LiteralPath ($fullPath + $suffix) -Destination ($snapshotDb + $suffix)
            }
        }
        $script:SqliteReadSnapshots[$fullPath] = $snapshotDb
        return @([CodexSyncSqlite]::Query($snapshotDb, $Sql, $Parameters))
    }
}

function Clear-SqliteReadSnapshots {
    foreach ($snapshot in @($script:SqliteReadSnapshots.Values)) {
        $dir = Split-Path -Parent $snapshot
        if ($dir -and ([IO.Path]::GetFileName($dir) -like 'codex-session-sync-snapshot-*') -and (Test-Path -LiteralPath $dir)) {
            Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
    $script:SqliteReadSnapshots = @{}
}

function Invoke-SqliteExecute([string]$Path, [string]$Sql, [object[]]$Parameters = @()) {
    if (-not (Test-Path -LiteralPath $Path)) { throw "SQLite 数据库不存在: $Path" }
    Initialize-SqliteNative
    return [CodexSyncSqlite]::Execute((Get-FullPath $Path), $Sql, $Parameters)
}

function Invoke-SqliteBatch([string]$Path, [string[]]$Sql, [object[][]]$Parameters) {
    if (-not (Test-Path -LiteralPath $Path)) { throw "SQLite 数据库不存在: $Path" }
    Initialize-SqliteNative
    return [CodexSyncSqlite]::ExecuteBatch((Get-FullPath $Path), $Sql, $Parameters)
}

function Get-SqliteSchemaVersion([string]$Path) {
    $rows = @(Invoke-SqliteQuery $Path 'SELECT COALESCE(MAX(version), 0) AS version FROM _sqlx_migrations WHERE success = 1')
    if ($rows.Count -eq 0) { return 0 }
    return [int64]$rows[0]['version']
}

function Get-SqliteTableColumns([string]$Path, [string]$Table) {
    if ($Table -notmatch '^[A-Za-z_][A-Za-z0-9_]*$') { throw "无效表名: $Table" }
    return @((Invoke-SqliteQuery $Path "PRAGMA table_info(`"$Table`")") | ForEach-Object { [string]$_['name'] })
}

function ConvertTo-DateTimeFromEpoch($Milliseconds, $Seconds) {
    $ms = 0L
    if ($null -ne $Milliseconds) { $ms = [int64]$Milliseconds }
    if ($ms -le 0 -and $null -ne $Seconds) { $ms = [int64]$Seconds * 1000L }
    if ($ms -le 0) { return [datetime]::MinValue }
    return [DateTimeOffset]::FromUnixTimeMilliseconds($ms).LocalDateTime
}

function ConvertTo-DbJsonLine($Row) {
    $out = [ordered]@{}
    foreach ($key in @($Row.Keys)) {
        $value = $Row[$key]
        if ($value -is [byte[]]) {
            $out[$key] = [ordered]@{ __codex_sync_blob = [Convert]::ToBase64String($value) }
        } else {
            $out[$key] = $value
        }
    }
    return ($out | ConvertTo-Json -Compress -Depth 20)
}

function ConvertFrom-DbJsonValue($Value) {
    if ($null -eq $Value) { return $null }
    if ($Value.PSObject -and $Value.PSObject.Properties['__codex_sync_blob']) {
        return [Convert]::FromBase64String([string]$Value.__codex_sync_blob)
    }
    return $Value
}

# 读取 session_index.jsonl：id -> { Title（按 updated_at 取最新）, UpdatedAt, RawLines }
function Read-IndexMap([string]$Path) {
    $map = @{}
    foreach ($t in @(Read-Utf8Lines $Path)) {
        try { $obj = $t | ConvertFrom-Json } catch { continue }
        $rawId = Get-JsonProp $obj 'id'
        if (-not $rawId) { continue }
        $id = ([string]$rawId).ToLower()
        if (-not $map.ContainsKey($id)) {
            $map[$id] = [PSCustomObject]@{
                Title     = ''
                UpdatedAt = ''
                RawLines  = New-Object System.Collections.Generic.List[string]
            }
        }
        $e = $map[$id]
        $e.RawLines.Add($t)
        $name = [string](Get-JsonProp $obj 'thread_name')
        $upd = [string](Get-JsonProp $obj 'updated_at')
        if ($name -and ($upd -ge $e.UpdatedAt)) {
            $e.Title = $name
            $e.UpdatedAt = $upd
        }
    }
    return $map
}

# 读取 rollout 第一行（session_meta），取 cwd 与 id
function Get-SessionMeta([string]$FullPath) {
    $cwd = ''
    $id = ''
    try {
        $fs = [IO.File]::Open($FullPath, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
        $sr = New-Object System.IO.StreamReader($fs, [Text.Encoding]::UTF8)
        try { $first = $sr.ReadLine() } finally { $sr.Dispose() }
        if ($first) {
            $obj = $first | ConvertFrom-Json
            $payload = Get-JsonProp $obj 'payload'
            $p = if ($payload) { $payload } else { $obj }
            $cwd = [string](Get-JsonProp $p 'cwd')
            $id = [string](Get-JsonProp $p 'id')
        }
    } catch {}
    return [PSCustomObject]@{ Cwd = $cwd; Id = $id }
}

# 列出本机所有可迁移主会话，按修改时间倒序。
# 新版 Codex 以 SQLite 为主；JSONL 仅作为尚未迁移或仍保留 rollout 的兼容来源。
function Get-SessionList([string]$CodexHome, [switch]$IncludeArchived) {
    Clear-SqliteReadSnapshots
    $CodexHome = Get-FullPath $CodexHome
    $indexMap = Read-IndexMap (Join-Path $CodexHome 'session_index.jsonl')
    $fileMap = @{}
    $recoveryMap = @{}
    $zstdMap = @{}
    foreach ($root in $script:SessionRoots) {
        $rootDir = Join-Path $CodexHome $root
        if (-not (Test-Path -LiteralPath $rootDir)) { continue }
        $rootFull = (Get-Item -LiteralPath $rootDir).FullName.TrimEnd('\')
        foreach ($f in Get-ChildItem -LiteralPath $rootFull -Recurse -File -Filter '*.jsonl') {
            $meta = Get-SessionMeta $f.FullName
            $id = Get-SessionIdFromFile $f.Name
            if (-not $id -and $meta.Id) { $id = $meta.Id.ToLower() }
            if (-not $id) { continue }
            $fileMap[$id] = [PSCustomObject]@{
                File       = $f
                Meta       = $meta
                Root       = $root
                RelPath    = $f.FullName.Substring($rootFull.Length).TrimStart('\')
                Archived   = ($root -eq 'archived_sessions')
            }
        }
        foreach ($f in Get-ChildItem -LiteralPath $rootFull -Recurse -File -Filter '*.jsonl.zst') {
            if ($f.Name -notmatch '([0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12})\.jsonl\.zst$') { continue }
            $id = $Matches[1].ToLower()
            if (-not $zstdMap.ContainsKey($id) -or $f.LastWriteTime -gt $zstdMap[$id].File.LastWriteTime) {
                $zstdMap[$id] = [PSCustomObject]@{ File = $f; Root = $root; Archived = ($root -eq 'archived_sessions') }
            }
        }
    }
    $cwdBackupDir = Join-Path $CodexHome 'sessions\_cwd_backup'
    if (Test-Path -LiteralPath $cwdBackupDir) {
        foreach ($f in Get-ChildItem -LiteralPath $cwdBackupDir -Recurse -File -Filter '*.jsonl.bak') {
            $meta = Get-SessionMeta $f.FullName
            if (-not $meta.Id) { continue }
            $id = $meta.Id.ToLower()
            if (-not $recoveryMap.ContainsKey($id) -or $f.LastWriteTime -gt $recoveryMap[$id].File.LastWriteTime) {
                $recoveryMap[$id] = [PSCustomObject]@{ File = $f; Meta = $meta }
            }
        }
    }

    $list = New-Object System.Collections.Generic.List[object]
    $dbIds = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    $stateDb = Join-Path $CodexHome $script:StateDbName
    $historyDb = Join-Path $CodexHome $script:HistoryDbName
    if ((Test-Path -LiteralPath $stateDb) -and (Test-Path -LiteralPath $historyDb)) {
        $historyStats = @{}
        foreach ($stat in @(Invoke-SqliteQuery $historyDb 'SELECT thread_id, COUNT(*) AS item_count, COALESCE(SUM(LENGTH(item_json)), 0) AS item_bytes FROM thread_items GROUP BY thread_id')) {
            $historyStats[[string]$stat['thread_id']] = $stat
        }
        foreach ($row in @(Invoke-SqliteQuery $stateDb 'SELECT * FROM threads')) {
            $id = ([string]$row['id']).ToLower()
            $source = [string]$row['source']
            $threadSource = [string]$row['thread_source']
            $originator = [string]$row['originator']
            # source=vscode 也是 Codex Desktop 历史兼容值，不能据此排除。
            # 只保留明确由桌面端创建的主对话；排除真正 VS Code、来源不明及所有内部线程。
            $isInternal = $source -match '(?i)subagent|guardian' -or
                $threadSource -match '(?i)guardian_review|agent_forked_thread|subagent' -or $row['agent_role']
            if ($originator -cne 'Codex Desktop' -or $isInternal) { continue }
            $archived = ([int64]$row['archived'] -ne 0)
            if ($archived -and -not $IncludeArchived) { continue }
            [void]$dbIds.Add($id)
            $fileInfo = if ($fileMap.ContainsKey($id)) { $fileMap[$id] } else { $null }
            if (-not $fileInfo -and $recoveryMap.ContainsKey($id)) {
                $recovery = $recoveryMap[$id]
                $location = Get-RolloutPackageLocation $CodexHome ([string]$row['rollout_path']) $archived $recovery.File.Name
                if ($location) {
                    $fileInfo = [PSCustomObject]@{
                        File       = $recovery.File
                        Meta       = $recovery.Meta
                        Root       = $location.Root
                        RelPath    = $location.RelPath
                        Archived   = $archived
                        Recovered  = $true
                    }
                }
            }
            if (-not $fileInfo -and $zstdMap.ContainsKey($id)) {
                $compressed = $zstdMap[$id]
                $location = Get-RolloutPackageLocation $CodexHome ([string]$row['rollout_path']) $archived $compressed.File.Name
                if ($location) {
                    $fileInfo = [PSCustomObject]@{
                        File       = $compressed.File
                        Meta       = $null
                        Root       = $location.Root
                        RelPath    = $location.RelPath
                        Archived   = $archived
                        Compressed = $true
                    }
                }
            }
            $title = [string]$row['name']
            if (-not $title -and $indexMap.ContainsKey($id)) { $title = $indexMap[$id].Title }
            if (-not $title) { $title = [string]$row['title'] }
            if (-not $title) { $title = '(无标题)' }
            $lastWrite = ConvertTo-DateTimeFromEpoch $row['recency_at_ms'] $row['updated_at']
            if ($lastWrite -eq [datetime]::MinValue) { $lastWrite = ConvertTo-DateTimeFromEpoch $row['updated_at_ms'] $row['updated_at'] }
            $bytes = 0L
            if ($historyStats.ContainsKey($id)) { $bytes = [int64]$historyStats[$id]['item_bytes'] }
            if ($fileInfo) { $bytes += [int64]$fileInfo.File.Length }
            $list.Add([PSCustomObject]@{
                Key         = "db:$id"
                LastWrite   = $lastWrite
                Title       = $title
                Id          = $id
                SizeKB      = [math]::Round($bytes / 1KB, 1)
                Cwd         = [string]$row['cwd']
                Root        = $(if ($fileInfo) { $fileInfo.Root } else { $(if ($archived) { 'archived_sessions' } else { 'sessions' }) })
                RelPath     = $(if ($fileInfo) { $fileInfo.RelPath } else { '' })
                FullName    = $(if ($fileInfo) { $fileInfo.File.FullName } else { '' })
                Archived    = $archived
                Storage     = 'database'
                Source      = $source
                ThreadSource = $threadSource
                Originator  = $originator
                HasRollout  = [bool]$fileInfo
                RolloutSource = $(if ($fileInfo -and (Get-JsonProp $fileInfo 'Recovered')) { 'cwd_backup' } elseif ($fileInfo -and (Get-JsonProp $fileInfo 'Compressed')) { 'zstd' } elseif ($fileInfo) { 'rollout' } else { 'missing' })
                HasDatabase = $true
            })
        }
    }

    # 兼容尚未进入 state_5.sqlite 的旧式 JSONL；数据库中已知但被筛除的会话不会从这里绕过筛选。
    foreach ($id in @($fileMap.Keys)) {
        if ($dbIds.Contains($id)) { continue }
        $fileInfo = $fileMap[$id]
        # 若 state DB 中有同 ID，说明它是被上面的来源规则排除的会话。
        if (Test-Path -LiteralPath $stateDb) {
            $known = @(Invoke-SqliteQuery $stateDb 'SELECT 1 AS found FROM threads WHERE id = ? LIMIT 1' @($id))
            if ($known.Count -gt 0) { continue }
        }
        if ($fileInfo.Archived -and -not $IncludeArchived) { continue }
        $title = '(无标题)'
        if ($indexMap.ContainsKey($id) -and $indexMap[$id].Title) { $title = $indexMap[$id].Title }
        $list.Add([PSCustomObject]@{
            Key         = "file:$($fileInfo.File.FullName)"
            LastWrite   = $fileInfo.File.LastWriteTime
            Title       = $title
            Id          = $id
            SizeKB      = [math]::Round($fileInfo.File.Length / 1KB, 1)
            Cwd         = $fileInfo.Meta.Cwd
            Root        = $fileInfo.Root
            RelPath     = $fileInfo.RelPath
            FullName    = $fileInfo.File.FullName
            Archived    = $fileInfo.Archived
            Storage     = 'jsonl'
            Source      = 'legacy-jsonl'
            ThreadSource = ''
            Originator  = ''
            HasRollout  = $true
            RolloutSource = 'rollout'
            HasDatabase = $false
        })
    }
    return @($list | Sort-Object LastWrite -Descending)
}

# 注意：函数返回值会被 PowerShell 展开，调用处一律用 @(Get-CodexProcess) 再取 .Count
function Get-CodexProcess {
    return @(Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.ProcessName -like 'codex*' })
}

# 带来源说明的 Codex 进程列表：Id / Name / Kind / Path
function Get-CodexProcessInfo {
    $procs = @(Get-CodexProcess)
    if ($procs.Count -eq 0) { return @() }
    $result = foreach ($p in $procs) {
        $path = ''
        $parentName = ''
        try {
            $c = Get-CimInstance Win32_Process -Filter "ProcessId=$($p.Id)" -ErrorAction Stop
            if ($c) {
                $path = [string]$c.ExecutablePath
                $par = Get-CimInstance Win32_Process -Filter "ProcessId=$($c.ParentProcessId)" -ErrorAction SilentlyContinue
                if ($par) { $parentName = [string]$par.Name }
            }
        } catch {}
        $kind = if ($path -like '*\.vscode*\extensions\*' -or $parentName -eq 'Code.exe') { 'VS Code 扩展' }
            elseif (($path -like '*\WindowsApps\*') -or ($p.ProcessName -ceq 'Codex')) { '桌面应用' }
            elseif (-not $path) { '无法读取路径（可能需要管理员权限）' }
            else { 'CLI / 其他' }
        [PSCustomObject]@{ Id = $p.Id; Name = $p.ProcessName; Kind = $kind; Path = $path }
    }
    return @($result)
}

function Test-SameFile([string]$A, [string]$B) {
    $fa = Get-Item -LiteralPath $A
    $fb = Get-Item -LiteralPath $B
    if ($fa.Length -ne $fb.Length) { return $false }
    return (Get-FileHash -LiteralPath $A -Algorithm SHA256).Hash -eq (Get-FileHash -LiteralPath $B -Algorithm SHA256).Hash
}

function Get-StatusText([string]$Status) {
    switch ($Status) {
        'New'     { return '新会话' }
        'Same'    { return '已存在（相同）' }
        'Differs' { return '已存在但内容不同' }
        'Missing' { return '包内缺少文件' }
        default   { return '路径无效' }
    }
}

# ---------------------------------------------------------------------------
# 导出
# ---------------------------------------------------------------------------

function Get-DbSessionTableRows([string]$DbKind, [string]$DbPath, [string]$Table, [string]$Id) {
    if ($DbKind -eq 'state') {
        switch ($Table) {
            'projects'             { return @(Invoke-SqliteQuery $DbPath 'SELECT * FROM projects WHERE id = (SELECT project_id FROM threads WHERE id = ?) ORDER BY id' @($Id)) }
            'project_roots'        { return @(Invoke-SqliteQuery $DbPath 'SELECT * FROM project_roots WHERE project_id = (SELECT project_id FROM threads WHERE id = ?) ORDER BY position' @($Id)) }
            'thread_sections'      { return @(Invoke-SqliteQuery $DbPath 'SELECT * FROM thread_sections WHERE id = (SELECT thread_section_id FROM threads WHERE id = ?) ORDER BY id' @($Id)) }
            'threads'              { return @(Invoke-SqliteQuery $DbPath 'SELECT * FROM threads WHERE id = ? ORDER BY id' @($Id)) }
            'thread_attachments'   { return @(Invoke-SqliteQuery $DbPath 'SELECT * FROM thread_attachments WHERE thread_id = ? ORDER BY id' @($Id)) }
            'thread_dynamic_tools' { return @(Invoke-SqliteQuery $DbPath 'SELECT * FROM thread_dynamic_tools WHERE thread_id = ? ORDER BY position' @($Id)) }
            'thread_read_receipts' { return @(Invoke-SqliteQuery $DbPath 'SELECT * FROM thread_read_receipts WHERE thread_id = ? ORDER BY thread_id' @($Id)) }
            'thread_spawn_edges'   { return @(Invoke-SqliteQuery $DbPath 'SELECT * FROM thread_spawn_edges WHERE parent_thread_id = ? OR child_thread_id = ? ORDER BY child_thread_id' @($Id, $Id)) }
            'session_model_ids'    { return @(Invoke-SqliteQuery $DbPath 'SELECT * FROM session_model_ids WHERE session_id = ? ORDER BY kind, ordinal' @($Id)) }
            default                { throw "不支持的 state 表: $Table" }
        }
    }
    switch ($Table) {
        'thread_history_projection_state' { return @(Invoke-SqliteQuery $DbPath 'SELECT * FROM thread_history_projection_state WHERE thread_id = ? ORDER BY thread_id' @($Id)) }
        'thread_items'                    { return @(Invoke-SqliteQuery $DbPath 'SELECT * FROM thread_items WHERE thread_id = ? ORDER BY rollout_ordinal, turn_id, item_id' @($Id)) }
        'thread_realtime_items'           { return @(Invoke-SqliteQuery $DbPath 'SELECT * FROM thread_realtime_items WHERE thread_id = ? ORDER BY rollout_ordinal, item_id' @($Id)) }
        'thread_turns'                    { return @(Invoke-SqliteQuery $DbPath 'SELECT * FROM thread_turns WHERE thread_id = ? ORDER BY rollout_ordinal, turn_id' @($Id)) }
        default                           { throw "不支持的 history 表: $Table" }
    }
}

function Export-DbSession([string]$CodexHome, [string]$OutDir, [string]$Id) {
    $stateDb = Join-Path $CodexHome $script:StateDbName
    $historyDb = Join-Path $CodexHome $script:HistoryDbName
    $sessionDir = Join-Path (Join-Path $OutDir 'database') $Id
    New-Item -ItemType Directory -Path $sessionDir -Force | Out-Null
    $counts = [ordered]@{}
    $threadUpdatedAtMs = 0L
    foreach ($table in $script:StateDbTables) {
        $rows = @(Get-DbSessionTableRows 'state' $stateDb $table $Id)
        if ($table -eq 'threads' -and $rows.Count -eq 1) {
            if ($null -ne $rows[0]['updated_at_ms']) { $threadUpdatedAtMs = [int64]$rows[0]['updated_at_ms'] }
            if ($threadUpdatedAtMs -le 0) { $threadUpdatedAtMs = [int64]$rows[0]['updated_at'] * 1000L }
        }
        $lines = @($rows | ForEach-Object { ConvertTo-DbJsonLine $_ })
        if ($lines.Count -gt 0) { Write-Utf8Lines (Join-Path $sessionDir "state_$table.jsonl") $lines }
        $counts["state.$table"] = $lines.Count
    }
    foreach ($table in $script:HistoryDbTables) {
        $rows = @(Get-DbSessionTableRows 'history' $historyDb $table $Id)
        $lines = @($rows | ForEach-Object { ConvertTo-DbJsonLine $_ })
        if ($lines.Count -gt 0) { Write-Utf8Lines (Join-Path $sessionDir "history_$table.jsonl") $lines }
        $counts["history.$table"] = $lines.Count
    }
    if ([int]$counts['state.threads'] -ne 1) { throw "数据库中找不到会话元数据: $Id" }
    return [PSCustomObject]@{
        RelativePath = "database/$Id"
        Counts       = $counts
        ItemCount    = [int]$counts['history.thread_items']
        UpdatedAtMs  = $threadUpdatedAtMs
    }
}

function Invoke-Export {
    param(
        [object[]]$Sessions,
        [string]$CodexHome,
        [string]$TargetDir,
        [scriptblock]$Log = $script:DefaultLog
    )
    if (-not $Sessions -or $Sessions.Count -eq 0) { throw '没有选中任何会话。' }
    Clear-SqliteReadSnapshots
    $CodexHome = Get-FullPath $CodexHome
    $indexMap = Read-IndexMap (Join-Path $CodexHome 'session_index.jsonl')

    $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
    $outDir = Join-Path (Get-FullPath $TargetDir) "$($env:COMPUTERNAME)_$stamp"
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null

    $manifestSessions = New-Object System.Collections.Generic.List[object]
    $indexLines = New-Object System.Collections.Generic.List[string]

    $stateDb = Join-Path $CodexHome $script:StateDbName
    $historyDb = Join-Path $CodexHome $script:HistoryDbName
    $hasDatabaseSessions = @($Sessions | Where-Object { $_.Storage -eq 'database' }).Count -gt 0
    $stateSchema = if ($hasDatabaseSessions) { Get-SqliteSchemaVersion $stateDb } else { 0 }
    $historySchema = if ($hasDatabaseSessions) { Get-SqliteSchemaVersion $historyDb } else { 0 }

    foreach ($s in $Sessions) {
        $dbExport = $null
        if ($s.Storage -eq 'database') {
            $dbExport = Export-DbSession $CodexHome $outDir $s.Id
        }
        $rolloutIncluded = [bool]($s.FullName -and $s.RelPath -and (Test-Path -LiteralPath $s.FullName))
        if ($rolloutIncluded) {
            $dst = Join-Path (Join-Path $outDir $s.Root) $s.RelPath
            $parent = Split-Path -Parent $dst
            if (-not (Test-Path -LiteralPath $parent)) { New-Item -ItemType Directory -Path $parent -Force | Out-Null }
            if ((Get-JsonProp $s 'RolloutSource') -eq 'zstd') {
                Expand-ZstdRollout $s.FullName $dst
                $expandedMeta = Get-SessionMeta $dst
                if (-not $expandedMeta.Id -or $expandedMeta.Id -ine $s.Id) {
                    throw "解压后的 rollout 会话 ID 不匹配: $($s.Id)"
                }
            } else {
                Copy-Item -LiteralPath $s.FullName -Destination $dst -Force
            }
        }

        if ($s.Id -and $indexMap.ContainsKey($s.Id)) {
            foreach ($l in $indexMap[$s.Id].RawLines) { $indexLines.Add($l) }
        }
        $manifestSessions.Add([PSCustomObject]@{
            id         = $s.Id
            title      = $s.Title
            root       = $s.Root
            rel_path   = $s.RelPath
            cwd        = $s.Cwd
            last_write = $s.LastWrite.ToString('yyyy-MM-dd HH:mm')
            size_kb    = $s.SizeKB
            storage    = $s.Storage
            database_path = $(if ($dbExport) { $dbExport.RelativePath } else { $null })
            database_item_count = $(if ($dbExport) { $dbExport.ItemCount } else { $null })
            database_updated_at_ms = $(if ($dbExport) { $dbExport.UpdatedAtMs } else { $null })
            rollout_included = $rolloutIncluded
            rollout_source = $(if ($rolloutIncluded) { [string](Get-JsonProp $s 'RolloutSource') } else { 'missing' })
        })
        $null = & $Log "  已导出: $($s.Title)  [$($s.Id)]"
        if ($rolloutIncluded -and (Get-JsonProp $s 'RolloutSource') -eq 'cwd_backup') {
            $null = & $Log "    已从 _cwd_backup 恢复缺失的 rollout。"
        }
        if ($rolloutIncluded -and (Get-JsonProp $s 'RolloutSource') -eq 'zstd') {
            $null = & $Log "    已从 .jsonl.zst 解压恢复缺失的 rollout。"
        }
        if ($s.Storage -eq 'database' -and -not $rolloutIncluded) {
            $null = & $Log "    警告：来源端缺少 rollout 文件；历史可以迁移，但该会话可能无法继续。"
        }
    }

    if ($indexLines.Count -gt 0) {
        Write-Utf8Lines (Join-Path $outDir 'session_index.jsonl') $indexLines.ToArray()
    }
    $manifest = [PSCustomObject]@{
        tool           = 'codex-session-sync'
        format_version = 4
        source_host    = $env:COMPUTERNAME
        source_home    = $CodexHome
        exported_at    = (Get-Date).ToString('o')
        count          = $manifestSessions.Count
        database       = $(if ($hasDatabaseSessions) {
            [PSCustomObject]@{
                state_file      = $script:StateDbName
                state_schema    = $stateSchema
                history_file    = $script:HistoryDbName
                history_schema  = $historySchema
            }
        } else { $null })
        sessions       = $manifestSessions.ToArray()
    }
    Write-Utf8Lines (Join-Path $outDir 'manifest.json') @(($manifest | ConvertTo-Json -Depth 6))

    $null = & $Log "导出完成: $outDir"
    $null = & $Log "共导出 $($manifestSessions.Count) 个对话，索引行 $($indexLines.Count) 条。"
    return [PSCustomObject]@{ OutDir = $outDir; Count = $manifestSessions.Count; IndexLines = $indexLines.Count }
}

# ---------------------------------------------------------------------------
# 导入
# ---------------------------------------------------------------------------

function Read-PackageManifest([string]$PackageDir) {
    $mf = Join-Path $PackageDir 'manifest.json'
    if (-not (Test-Path -LiteralPath $mf)) { throw "目录中没有 manifest.json: $PackageDir" }
    $manifest = [IO.File]::ReadAllText($mf, [Text.Encoding]::UTF8) | ConvertFrom-Json
    if (-not $manifest.PSObject.Properties['sessions']) { throw "manifest.json 中缺少 sessions 字段: $mf" }
    return $manifest
}

# 计算每个会话的导入状态：New / Same / Differs / Missing / Invalid
function Get-ImportPlan([string]$PackageDir, [string]$CodexHome) {
    Clear-SqliteReadSnapshots
    $PackageDir = Get-FullPath $PackageDir
    $CodexHome = Get-FullPath $CodexHome
    $manifest = Read-PackageManifest $PackageDir
    $targetStateDb = Join-Path $CodexHome $script:StateDbName
    $targetHistoryDb = Join-Path $CodexHome $script:HistoryDbName
    $packageDatabase = Get-JsonProp $manifest 'database'
    if ($packageDatabase -and (Test-Path -LiteralPath $targetStateDb) -and (Test-Path -LiteralPath $targetHistoryDb)) {
        $targetStateSchema = Get-SqliteSchemaVersion $targetStateDb
        $targetHistorySchema = Get-SqliteSchemaVersion $targetHistoryDb
        $sourceStateSchema = [int64](Get-JsonProp $packageDatabase 'state_schema')
        $sourceHistorySchema = [int64](Get-JsonProp $packageDatabase 'history_schema')
        if ($targetStateSchema -lt $sourceStateSchema -or $targetHistorySchema -lt $sourceHistorySchema) {
            throw "目标 Codex 数据库版本较旧（state $targetStateSchema/$sourceStateSchema, history $targetHistorySchema/$sourceHistorySchema）。请先升级目标电脑 Codex。"
        }
    }
    $items = foreach ($s in @($manifest.sessions)) {
        $storage = [string](Get-JsonProp $s 'storage')
        if (-not $storage) { $storage = 'jsonl' }
        $root = [string](Get-JsonProp $s 'root')
        if (-not $root) { $root = 'sessions' }   # 兼容旧版导出包
        $rel = [string](Get-JsonProp $s 'rel_path')
        $src = $null
        $dst = $null
        $dbDir = $null
        $existingThread = @()
        $targetRolloutPath = $null
        $needsRolloutRepair = $false
        if ($storage -eq 'database') {
            $id = [string](Get-JsonProp $s 'id')
            $dbRel = [string](Get-JsonProp $s 'database_path')
            $valid = ($id -match '^[0-9a-fA-F-]{36}$') -and $dbRel -and
                -not [IO.Path]::IsPathRooted($dbRel) -and ($dbRel -notmatch '(^|[\\/])\.\.([\\/]|$)')
            if ($valid) { $dbDir = Join-Path $PackageDir $dbRel }
            if (-not $valid -or -not (Test-Path -LiteralPath (Join-Path $dbDir 'state_threads.jsonl'))) {
                $status = 'Invalid'
            } elseif (-not (Test-Path -LiteralPath $targetStateDb) -or -not (Test-Path -LiteralPath $targetHistoryDb)) {
                $status = 'Missing'
            } else {
                $existingThread = @(Invoke-SqliteQuery $targetStateDb 'SELECT updated_at, updated_at_ms, rollout_path FROM threads WHERE id = ?' @($id))
                if ($existingThread.Count -eq 0) {
                    $status = 'New'
                } else {
                    $targetUpdated = if ($null -ne $existingThread[0]['updated_at_ms'] -and [int64]$existingThread[0]['updated_at_ms'] -gt 0) {
                        [int64]$existingThread[0]['updated_at_ms']
                    } else { [int64]$existingThread[0]['updated_at'] * 1000L }
                    $countRows = @(Invoke-SqliteQuery $targetHistoryDb 'SELECT COUNT(*) AS n FROM thread_items WHERE thread_id = ?' @($id))
                    $targetCount = [int64]$countRows[0]['n']
                    $packageUpdated = [int64](Get-JsonProp $s 'database_updated_at_ms')
                    $packageCount = [int64](Get-JsonProp $s 'database_item_count')
                    if ($targetUpdated -eq $packageUpdated -and $targetCount -eq $packageCount) { $status = 'Same' }
                    else { $status = 'Differs' }
                }
            }
            # 数据库会话可能仍有 rollout 文件；包中存在时也一并处理。
            if ($rel -and ($script:SessionRoots -contains $root) -and -not [IO.Path]::IsPathRooted($rel) -and ($rel -notmatch '(^|[\\/])\.\.([\\/]|$)')) {
                $candidate = Join-Path (Join-Path $PackageDir $root) $rel
                if (Test-Path -LiteralPath $candidate) {
                    $src = $candidate
                    $dst = Join-Path (Join-Path $CodexHome $root) $rel
                    $targetRolloutPath = Get-FullPath $dst
                    if (-not (Test-Path -LiteralPath $dst)) {
                        $needsRolloutRepair = $true
                    } elseif ($existingThread.Count -gt 0) {
                        $storedRolloutPath = [string]$existingThread[0]['rollout_path']
                        if (-not (Test-SamePath $storedRolloutPath $targetRolloutPath)) { $needsRolloutRepair = $true }
                    }
                }
            }
        } else {
            $valid = ($script:SessionRoots -contains $root) -and $rel -and
                -not [IO.Path]::IsPathRooted($rel) -and ($rel -notmatch '(^|[\\/])\.\.([\\/]|$)')
            if (-not $valid) {
                $status = 'Invalid'
            } else {
                $src = Join-Path (Join-Path $PackageDir $root) $rel
                $dst = Join-Path (Join-Path $CodexHome $root) $rel
                if (-not (Test-Path -LiteralPath $src)) { $status = 'Missing' }
                elseif (-not (Test-Path -LiteralPath $dst)) { $status = 'New' }
                elseif (Test-SameFile $src $dst) { $status = 'Same' }
                else { $status = 'Differs' }
            }
        }
        $title = [string](Get-JsonProp $s 'title')
        [PSCustomObject]@{
            Status  = $status
            Title   = $(if ($title) { $title } else { '(无标题)' })
            Id      = [string](Get-JsonProp $s 'id')
            Root    = $root
            RelPath = $rel
            Cwd     = [string](Get-JsonProp $s 'cwd')
            Src     = $src
            Dst     = $dst
            Storage = $storage
            DbDir   = $dbDir
            TargetRolloutPath = $targetRolloutPath
            NeedsRolloutRepair = $needsRolloutRepair
        }
    }
    return [PSCustomObject]@{ Manifest = $manifest; Items = @($items); PackageDir = $PackageDir; CodexHome = $CodexHome }
}

function Read-DbPackageRows([string]$DbDir, [string]$Kind, [string]$Table) {
    $path = Join-Path $DbDir "${Kind}_$Table.jsonl"
    if (-not (Test-Path -LiteralPath $path)) { return @() }
    $rows = foreach ($line in @(Read-Utf8Lines $path)) {
        try { $line | ConvertFrom-Json } catch { throw "数据库包记录损坏: $path`n$($_.Exception.Message)" }
    }
    return @($rows)
}

function Add-DbInsertCommands {
    param(
        [System.Collections.Generic.List[string]]$SqlList,
        [System.Collections.Generic.List[object[]]]$ParameterList,
        [string]$DbPath,
        [string]$Table,
        [object[]]$Rows,
        [switch]$Ignore
    )
    if (-not $Rows -or $Rows.Count -eq 0) { return }
    $targetColumns = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    foreach ($column in @(Get-SqliteTableColumns $DbPath $Table)) { [void]$targetColumns.Add($column) }
    foreach ($row in $Rows) {
        $columns = @($row.PSObject.Properties.Name | Where-Object { $targetColumns.Contains($_) })
        if ($columns.Count -eq 0) { throw "目标表 $Table 没有与导出包兼容的字段。" }
        $quoted = @($columns | ForEach-Object { '"' + $_ + '"' }) -join ', '
        $marks = @($columns | ForEach-Object { '?' }) -join ', '
        $verb = if ($Ignore) { 'INSERT OR IGNORE' } else { 'INSERT' }
        $SqlList.Add("$verb INTO `"$Table`" ($quoted) VALUES ($marks)")
        [object[]]$values = @($columns | ForEach-Object { ConvertFrom-DbJsonValue $row.$_ })
        $ParameterList.Add($values)
    }
}

function Import-DbSession([object]$Item, [string]$CodexHome, [switch]$Replace) {
    $stateDb = Join-Path $CodexHome $script:StateDbName
    $historyDb = Join-Path $CodexHome $script:HistoryDbName
    $id = $Item.Id
    $targetRolloutPath = [string](Get-JsonProp $Item 'TargetRolloutPath')

    $stateSql = New-Object 'System.Collections.Generic.List[string]'
    $stateParams = New-Object 'System.Collections.Generic.List[object[]]'
    if ($Replace) {
        foreach ($table in @('thread_attachments', 'thread_dynamic_tools', 'thread_read_receipts', 'session_model_ids')) {
            $column = if ($table -eq 'session_model_ids') { 'session_id' } else { 'thread_id' }
            $stateSql.Add("DELETE FROM `"$table`" WHERE `"$column`" = ?")
            $stateParams.Add([object[]]@($id))
        }
        $stateSql.Add('DELETE FROM "thread_spawn_edges" WHERE parent_thread_id = ? OR child_thread_id = ?')
        $stateParams.Add([object[]]@($id, $id))
        $stateSql.Add('DELETE FROM "threads" WHERE id = ?')
        $stateParams.Add([object[]]@($id))
    }
    foreach ($table in $script:StateDbTables) {
        $rows = @(Read-DbPackageRows $Item.DbDir 'state' $table)
        if ($table -eq 'threads' -and $targetRolloutPath) {
            foreach ($row in $rows) {
                if ($row.PSObject.Properties['rollout_path']) { $row.rollout_path = $targetRolloutPath }
            }
        }
        $ignore = @('projects', 'project_roots', 'thread_sections') -contains $table
        Add-DbInsertCommands $stateSql $stateParams $stateDb $table $rows -Ignore:$ignore
    }

    $historySql = New-Object 'System.Collections.Generic.List[string]'
    $historyParams = New-Object 'System.Collections.Generic.List[object[]]'
    if ($Replace) {
        foreach ($table in $script:HistoryDbTables) {
            $historySql.Add("DELETE FROM `"$table`" WHERE thread_id = ?")
            $historyParams.Add([object[]]@($id))
        }
    }
    foreach ($table in $script:HistoryDbTables) {
        $rows = @(Read-DbPackageRows $Item.DbDir 'history' $table)
        Add-DbInsertCommands $historySql $historyParams $historyDb $table $rows
    }

    [void](Invoke-SqliteBatch $stateDb $stateSql.ToArray() $stateParams.ToArray())
    try {
        [void](Invoke-SqliteBatch $historyDb $historySql.ToArray() $historyParams.ToArray())
    } catch {
        # 两个数据库不能共享事务；调用方持有完整数据库备份并会报告恢复位置。
        throw
    }
}

function Backup-CodexDatabases([string]$CodexHome, [string]$BackupDir) {
    if (-not (Test-Path -LiteralPath $BackupDir)) { New-Item -ItemType Directory -Path $BackupDir -Force | Out-Null }
    foreach ($name in @($script:StateDbName, $script:HistoryDbName)) {
        foreach ($suffix in @('', '-wal', '-shm')) {
            $src = Join-Path $CodexHome ($name + $suffix)
            if (Test-Path -LiteralPath $src) { Copy-Item -LiteralPath $src -Destination (Join-Path $BackupDir ($name + $suffix)) -Force }
        }
    }
}

function Invoke-Import {
    param(
        [string]$PackageDir,
        [string]$CodexHome,
        [switch]$Force,
        [scriptblock]$Log = $script:DefaultLog
    )
    $plan = Get-ImportPlan $PackageDir $CodexHome
    $PackageDir = $plan.PackageDir
    $CodexHome = $plan.CodexHome
    $null = & $Log "准备导入来自 [$($plan.Manifest.source_host)] 的 $($plan.Items.Count) 个对话到 [$CodexHome] ..."

    $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
    $backupDir = Join-Path $CodexHome "session-sync-backups\$stamp"
    $usedBackup = $false
    $copied = 0; $skipped = 0; $replaced = 0; $repaired = 0; $problems = 0
    $differs = New-Object System.Collections.Generic.List[object]

    $databaseWrites = @($plan.Items | Where-Object {
        $_.Storage -eq 'database' -and ($_.Status -eq 'New' -or ($_.Status -eq 'Differs' -and $Force) -or
            ($_.Status -eq 'Same' -and $_.NeedsRolloutRepair))
    })
    if ($databaseWrites.Count -gt 0) {
        if (@(Get-CodexProcess).Count -gt 0) {
            throw '数据库会话导入要求完全退出 Codex（桌面应用、CLI 和 VS Code 扩展），不能在运行中继续。'
        }
        Backup-CodexDatabases $CodexHome $backupDir
        $usedBackup = $true
        $null = & $Log "已备份目标数据库: $backupDir"
    }

    foreach ($it in $plan.Items) {
        if ($it.Storage -eq 'database') {
            $repairSame = ($it.Status -eq 'Same' -and $it.NeedsRolloutRepair)
            if ($it.Status -eq 'New' -or ($it.Status -eq 'Differs' -and $Force) -or $repairSame) {
                # 先补齐 rollout，再写入/修复数据库路径，避免数据库指向尚未复制的文件。
                if ($it.Src -and $it.Dst) {
                    $parent = Split-Path -Parent $it.Dst
                    if (-not (Test-Path -LiteralPath $parent)) { New-Item -ItemType Directory -Path $parent -Force | Out-Null }
                    if (-not (Test-Path -LiteralPath $it.Dst)) {
                        Copy-Item -LiteralPath $it.Src -Destination $it.Dst
                    } elseif ($Force -and -not (Test-SameFile $it.Src $it.Dst)) {
                        $bak = Join-Path (Join-Path $backupDir $it.Root) $it.RelPath
                        $bakParent = Split-Path -Parent $bak
                        if (-not (Test-Path -LiteralPath $bakParent)) { New-Item -ItemType Directory -Path $bakParent -Force | Out-Null }
                        Copy-Item -LiteralPath $it.Dst -Destination $bak -Force
                        Copy-Item -LiteralPath $it.Src -Destination $it.Dst -Force
                    }
                }
                if ($repairSame) {
                    [void](Invoke-SqliteExecute (Join-Path $CodexHome $script:StateDbName) `
                        'UPDATE threads SET rollout_path = ? WHERE id = ?' @($it.TargetRolloutPath, $it.Id))
                    $repaired++
                    $null = & $Log "  已补齐 rollout 并修复路径: $($it.Title)"
                } else {
                    Import-DbSession $it $CodexHome -Replace:($it.Status -eq 'Differs')
                }
                if ($it.Status -eq 'Differs') {
                    $replaced++
                    $null = & $Log "  已覆盖数据库对话（整库备份已保存）: $($it.Title)"
                } elseif ($it.Status -eq 'New') {
                    $copied++
                    $null = & $Log "  已增量导入数据库对话: $($it.Title)"
                }
            } elseif ($it.Status -eq 'Same') {
                $skipped++
            } elseif ($it.Status -eq 'Differs') {
                $differs.Add($it)
                $null = & $Log "  数据库中已存在不同版本，未覆盖: $($it.Title)"
            } else {
                $problems++
                $null = & $Log "  跳过（$(Get-StatusText $it.Status)）: $($it.Title)  database\$($it.Id)"
            }
            continue
        }
        if ($it.Status -eq 'New' -or ($it.Status -eq 'Differs' -and $Force)) {
            $parent = Split-Path -Parent $it.Dst
            if (-not (Test-Path -LiteralPath $parent)) { New-Item -ItemType Directory -Path $parent -Force | Out-Null }
            if ($it.Status -eq 'Differs') {
                $bak = Join-Path (Join-Path $backupDir $it.Root) $it.RelPath
                $bakParent = Split-Path -Parent $bak
                if (-not (Test-Path -LiteralPath $bakParent)) { New-Item -ItemType Directory -Path $bakParent -Force | Out-Null }
                Copy-Item -LiteralPath $it.Dst -Destination $bak -Force
                $usedBackup = $true
                Copy-Item -LiteralPath $it.Src -Destination $it.Dst -Force
                $replaced++
                $null = & $Log "  已覆盖（旧文件已备份）: $($it.Title)"
            } else {
                Copy-Item -LiteralPath $it.Src -Destination $it.Dst
                $copied++
                $null = & $Log "  已导入: $($it.Title)"
            }
        } elseif ($it.Status -eq 'Same') {
            $skipped++
        } elseif ($it.Status -eq 'Differs') {
            $differs.Add($it)
            $null = & $Log "  已存在但内容不同，未覆盖: $($it.Title)"
        } else {
            $problems++
            $null = & $Log "  跳过（$(Get-StatusText $it.Status)）: $($it.Title)  $($it.Root)\$($it.RelPath)"
        }
    }

    # 合并 session_index.jsonl：保留原有行，追加包内新行；完全相同的行去重；
    # 若本机同一 id 已有更新（updated_at 更大或相等）的命名，则不追加旧命名。
    $indexFile = Join-Path $CodexHome 'session_index.jsonl'
    $existing = @(Read-Utf8Lines $indexFile)
    $incoming = @(Read-Utf8Lines (Join-Path $PackageDir 'session_index.jsonl'))
    $latest = @{}
    foreach ($t in $existing) {
        try { $o = $t | ConvertFrom-Json } catch { continue }
        $oid = [string](Get-JsonProp $o 'id')
        if (-not $oid) { continue }
        $oid = $oid.ToLower()
        $u = [string](Get-JsonProp $o 'updated_at')
        if (-not $latest.ContainsKey($oid) -or $u -gt $latest[$oid]) { $latest[$oid] = $u }
    }
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::Ordinal)
    $merged = New-Object System.Collections.Generic.List[string]
    foreach ($t in $existing) { if ($seen.Add($t)) { $merged.Add($t) } }
    $added = 0
    foreach ($t in $incoming) {
        if ($seen.Contains($t)) { continue }
        try { $o = $t | ConvertFrom-Json } catch { continue }
        $oid = [string](Get-JsonProp $o 'id')
        if (-not $oid) { continue }
        $oid = $oid.ToLower()
        $u = [string](Get-JsonProp $o 'updated_at')
        if ($latest.ContainsKey($oid) -and $latest[$oid] -ge $u) { continue }
        [void]$seen.Add($t)
        $merged.Add($t)
        $added++
    }
    if ($added -gt 0) {
        if (Test-Path -LiteralPath $indexFile) {
            if (-not (Test-Path -LiteralPath $backupDir)) { New-Item -ItemType Directory -Path $backupDir -Force | Out-Null }
            Copy-Item -LiteralPath $indexFile -Destination (Join-Path $backupDir 'session_index.jsonl') -Force
            $usedBackup = $true
        }
        Write-Utf8Lines $indexFile $merged.ToArray()
    }

    $null = & $Log "导入完成！新导入 $copied 个 | 覆盖 $replaced 个 | rollout 修复 $repaired 个 | 相同跳过 $skipped 个 | 内容不同未覆盖 $($differs.Count) 个 | 问题 $problems 个"
    $null = & $Log "索引新增 $added 行，合并后共 $($merged.Count) 行。"
    if ($usedBackup) { $null = & $Log "备份目录: $backupDir" }
    if ($differs.Count -gt 0) { $null = & $Log "提示：有 $($differs.Count) 个会话内容不同未覆盖，勾选「覆盖」或使用 -Force 可覆盖（旧文件会自动备份）。" }

    return [PSCustomObject]@{
        Copied     = $copied
        Replaced   = $replaced
        Repaired   = $repaired
        Skipped    = $skipped
        Differs    = $differs.Count
        Problems   = $problems
        IndexAdded = $added
        IndexTotal = $merged.Count
        BackupDir  = $(if ($usedBackup) { $backupDir } else { $null })
    }
}

# ---------------------------------------------------------------------------
# 命令行交互选择
# ---------------------------------------------------------------------------

function Select-SessionsInteractive([object[]]$Sessions) {
    if (Get-Command Out-GridView -ErrorAction SilentlyContinue) {
        $rows = $Sessions | Select-Object `
            @{ n = '修改时间'; e = { $_.LastWrite.ToString('yyyy-MM-dd HH:mm') } },
            @{ n = '标题'; e = { $_.Title } },
            @{ n = '工作目录'; e = { $_.Cwd } },
            @{ n = '大小KB'; e = { $_.SizeKB } },
            @{ n = '会话ID'; e = { $_.Id } },
            Key
        $picked = @($rows | Out-GridView -Title '选择要导出的 Codex 对话（顶部可输入关键词筛选，Ctrl 多选，点 OK 确认）' -PassThru)
        $keys = @($picked | ForEach-Object { $_.Key })
        return @($Sessions | Where-Object { $keys -contains $_.Key })
    }

    for ($i = 0; $i -lt $Sessions.Count; $i++) {
        $s = $Sessions[$i]
        Write-Host ("{0,4}. {1}  {2}  {3}" -f ($i + 1), $s.LastWrite.ToString('yyyy-MM-dd HH:mm'), $s.Title, $s.Cwd)
    }
    $ans = Read-Host '输入要导出的编号（如 1,3,5-7），直接回车取消'
    $picked = New-Object 'System.Collections.Generic.SortedSet[int]'
    foreach ($part in ($ans -split '[,，\s]+')) {
        if ($part -match '^(\d+)-(\d+)$') {
            foreach ($n in ([int]$Matches[1])..([int]$Matches[2])) { [void]$picked.Add($n) }
        } elseif ($part -match '^\d+$') {
            [void]$picked.Add([int]$part)
        }
    }
    return @($picked | Where-Object { $_ -ge 1 -and $_ -le $Sessions.Count } | ForEach-Object { $Sessions[$_ - 1] })
}

# ---------------------------------------------------------------------------
# 图形界面
# ---------------------------------------------------------------------------

function ConvertTo-LikeLiteral([string]$Text) {
    $sb = New-Object System.Text.StringBuilder
    foreach ($c in $Text.ToCharArray()) {
        if ('[]*%'.IndexOf($c) -ge 0) { [void]$sb.Append("[$c]") }
        elseif ($c -eq "'") { [void]$sb.Append("''") }
        else { [void]$sb.Append($c) }
    }
    return $sb.ToString()
}

function New-UiLabel([string]$Text) {
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $Text
    $l.AutoSize = $true
    $l.Margin = New-Object System.Windows.Forms.Padding(3, 7, 3, 0)
    return $l
}

function New-UiButton([string]$Text) {
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $Text
    $b.AutoSize = $true
    $b.Padding = New-Object System.Windows.Forms.Padding(4, 0, 4, 0)
    return $b
}

function New-UiTextBox([int]$Width, [string]$Text = '') {
    $t = New-Object System.Windows.Forms.TextBox
    $t.Width = $Width
    $t.Text = $Text
    $t.Margin = New-Object System.Windows.Forms.Padding(3, 4, 3, 3)
    return $t
}

function New-UiFlow {
    $f = New-Object System.Windows.Forms.FlowLayoutPanel
    $f.AutoSize = $true
    $f.AutoSizeMode = 'GrowAndShrink'
    $f.WrapContents = $false
    $f.Dock = 'Fill'
    $f.Margin = New-Object System.Windows.Forms.Padding(0, 2, 0, 2)
    return $f
}

function New-UiTable([int]$Rows, [int]$FillRow) {
    $t = New-Object System.Windows.Forms.TableLayoutPanel
    $t.Dock = 'Fill'
    $t.ColumnCount = 1
    $t.RowCount = $Rows
    [void]$t.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Percent', 100)))
    for ($i = 0; $i -lt $Rows; $i++) {
        if ($i -eq $FillRow) { [void]$t.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('Percent', 100))) }
        else { [void]$t.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize'))) }
    }
    return $t
}

function New-UiGrid {
    $g = New-Object System.Windows.Forms.DataGridView
    $g.Dock = 'Fill'
    $g.AutoGenerateColumns = $false
    $g.AllowUserToAddRows = $false
    $g.AllowUserToDeleteRows = $false
    $g.AllowUserToResizeRows = $false
    $g.RowHeadersVisible = $false
    $g.SelectionMode = 'FullRowSelect'
    $g.MultiSelect = $true
    $g.BackgroundColor = [System.Drawing.SystemColors]::Window
    return $g
}

function Add-UiGridColumn($Grid, [string]$Prop, [string]$Header, [int]$Width, [switch]$CheckBox, [switch]$Fill, [string]$Format) {
    if ($CheckBox) {
        $c = New-Object System.Windows.Forms.DataGridViewCheckBoxColumn
        $c.ReadOnly = $false
    } else {
        $c = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
        $c.ReadOnly = $true
        $c.SortMode = 'Automatic'
    }
    $c.DataPropertyName = $Prop
    $c.Name = $Prop
    $c.HeaderText = $Header
    $c.Width = $Width
    if ($Fill) { $c.AutoSizeMode = 'Fill'; $c.MinimumWidth = $Width }
    if ($Format) { $c.DefaultCellStyle.Format = $Format }
    [void]$Grid.Columns.Add($c)
}

function Write-UiLog([string]$Message) {
    $box = $script:Ui.LogBox
    $box.AppendText("[$(Get-Date -Format 'HH:mm:ss')] $Message`r`n")
}

function Show-UiError([string]$Message) {
    Write-UiLog "错误: $Message"
    if (-not $script:Ui.Quiet) {
        [void][System.Windows.Forms.MessageBox]::Show($script:Ui.Form, $Message, '出错了', 'OK', 'Error')
    }
}

function Select-UiFolder([string]$Description, [string]$Initial) {
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    $dlg.Description = $Description
    if ($Initial -and (Test-Path -LiteralPath $Initial)) { $dlg.SelectedPath = $Initial }
    if ($dlg.ShowDialog($script:Ui.Form) -eq 'OK') { return $dlg.SelectedPath }
    return $null
}

function Update-UiCodexWarning {
    try {
        $procs = @(Get-CodexProcessInfo)
        $script:Ui.WarnPanel.Visible = ($procs.Count -gt 0)
        if ($procs.Count -gt 0) {
            $desc = ($procs | ForEach-Object { "$($_.Name).exe #$($_.Id)（$($_.Kind)）" }) -join '，'
            $script:Ui.WarnLabel.Text = "⚠ 检测到 Codex 正在运行：$desc。导出可以继续，导入前请先退出。"
        }
    } catch {
        $script:Ui.WarnPanel.Visible = $false
    }
}

function Stop-UiCodexProcess {
    $ui = $script:Ui
    $procs = @(Get-CodexProcessInfo)
    if ($procs.Count -eq 0) { Write-UiLog '没有检测到 Codex 进程。'; Update-UiCodexWarning; return }
    $lines = ($procs | ForEach-Object { "  $($_.Name).exe  PID $($_.Id)  [$($_.Kind)]`r`n    $($_.Path)" }) -join "`r`n"
    $msg = "将结束以下 Codex 进程：`r`n`r`n$lines`r`n`r`n" +
        "Codex 中未保存的操作可能丢失。VS Code 扩展的进程在 VS Code 运行时可能会被自动重新启动，" +
        "如需彻底停止，请关闭 VS Code 或禁用该扩展。`r`n`r`n确定要结束吗？"
    if (-not $ui.Quiet) {
        $ans = [System.Windows.Forms.MessageBox]::Show($ui.Form, $msg, '结束 Codex 进程', 'YesNo', 'Warning')
        if ($ans -ne 'Yes') { return }
    }
    foreach ($p in $procs) {
        try {
            Stop-Process -Id $p.Id -Force -ErrorAction Stop
            Write-UiLog "已结束 $($p.Name).exe (PID $($p.Id), $($p.Kind))"
        } catch {
            Write-UiLog "无法结束 $($p.Name).exe (PID $($p.Id))：$($_.Exception.Message)。可尝试以管理员身份运行本工具。"
        }
    }
    Start-Sleep -Milliseconds 800
    Update-UiCodexWarning
    $left = @(Get-CodexProcess)
    if ($left.Count -gt 0) { Write-UiLog "仍有 $($left.Count) 个 Codex 进程在运行（可能已被自动重启或权限不足）。" }
}

# 读取勾选值：行处于编辑状态时（刚点完勾选框）取 Proposed 版本
function Test-UiRowChecked([System.Data.DataRow]$Row) {
    if ($Row.HasVersion([System.Data.DataRowVersion]::Proposed)) {
        return [bool]$Row.Item('Sel', [System.Data.DataRowVersion]::Proposed)
    }
    return [bool]$Row.Item('Sel')
}

# 提交表格中未完成的编辑（只在按钮事件中调用，避免在单元格事件中重入）
function Complete-UiGridEdit {
    $g = $script:Ui.ExportGrid
    [void]$g.EndEdit()
    $cm = $g.BindingContext[$g.DataSource]
    if ($cm) { $cm.EndCurrentEdit() }
}

function Update-UiCount {
    $ui = $script:Ui
    $checked = 0
    foreach ($r in $ui.ExportTable.Rows) { if (Test-UiRowChecked $r) { $checked++ } }
    $ui.CountLabel.Text = "已勾选 $checked 个  |  当前显示 $($ui.ExportView.Count) 个  |  共 $($ui.ExportTable.Rows.Count) 个"
}

function Update-UiExportFilter {
    $ui = $script:Ui
    $parts = New-Object System.Collections.Generic.List[string]
    foreach ($term in ($ui.SearchBox.Text -split '\s+')) {
        if (-not $term) { continue }
        $e = ConvertTo-LikeLiteral $term
        $parts.Add("(Title LIKE '%$e%' OR Cwd LIKE '%$e%' OR Id LIKE '%$e%')")
    }
    $inv = [Globalization.CultureInfo]::InvariantCulture
    if ($ui.DateFrom.Checked) {
        $parts.Add("LastWrite >= #$($ui.DateFrom.Value.Date.ToString('MM/dd/yyyy', $inv))#")
    }
    if ($ui.DateTo.Checked) {
        $parts.Add("LastWrite < #$($ui.DateTo.Value.Date.AddDays(1).ToString('MM/dd/yyyy', $inv))#")
    }
    $ui.ExportView.RowFilter = ($parts -join ' AND ')
    Update-UiCount
}

function Import-UiSessions {
    $ui = $script:Ui
    try {
        $homePath = Get-FullPath $ui.HomeBox.Text.Trim()
        $list = @(Get-SessionList $homePath -IncludeArchived:$ui.ArchivedCheck.Checked)
        $ui.Sessions = @{}
        $ui.ExportTable.BeginLoadData()
        $ui.ExportTable.Rows.Clear()
        foreach ($s in $list) {
            $ui.Sessions[$s.Key] = $s
            $arch = if ($s.Archived) { '是' } else { '' }
            [void]$ui.ExportTable.Rows.Add($false, $s.LastWrite, $s.Title, $s.Cwd, [double]$s.SizeKB, $s.Id, $arch, $s.Key)
        }
        $ui.ExportTable.EndLoadData()
        Write-UiLog "已从 $homePath 加载 $($list.Count) 个会话。"
    } catch {
        Show-UiError $_.Exception.Message
    }
    Update-UiCount
}

function Set-UiSelection([string]$How) {
    $ui = $script:Ui
    Complete-UiGridEdit
    foreach ($rv in @($ui.ExportView)) {
        switch ($How) {
            'All'    { $rv.Row['Sel'] = $true }
            'None'   { $rv.Row['Sel'] = $false }
            'Invert' { $rv.Row['Sel'] = -not [bool]$rv.Row['Sel'] }
        }
    }
    Update-UiCount
}

function Get-UiCheckedSessions {
    $ui = $script:Ui
    Complete-UiGridEdit
    $result = foreach ($row in $ui.ExportTable.Select('', 'LastWrite DESC')) {
        if (Test-UiRowChecked $row) { $ui.Sessions[[string]$row['Key']] }
    }
    return @($result)
}

function Invoke-UiExport {
    $ui = $script:Ui
    $sessions = @(Get-UiCheckedSessions)
    if ($sessions.Count -eq 0) {
        Show-UiError '请先在列表中勾选要导出的会话。'
        return
    }
    $outRoot = $ui.OutBox.Text.Trim()
    if (-not $outRoot) { Show-UiError '请填写输出目录。'; return }
    try {
        $ui.Form.Cursor = 'WaitCursor'
        $r = Invoke-Export -Sessions $sessions -CodexHome $ui.HomeBox.Text.Trim() -TargetDir $outRoot -Log { param($m) Write-UiLog $m }
        $ui.LastExport = $r.OutDir
        $ui.OpenOutButton.Enabled = $true
        $ui.PkgBox.Text = $r.OutDir
    } catch {
        Show-UiError $_.Exception.Message
    } finally {
        $ui.Form.Cursor = 'Default'
    }
}

function Update-UiImportPreview {
    $ui = $script:Ui
    $ui.ImportTable.Rows.Clear()
    $ui.PkgInfo.Text = ''
    $pkg = $ui.PkgBox.Text.Trim()
    if (-not $pkg) { return }
    try {
        $plan = Get-ImportPlan $pkg $ui.HomeBox.Text.Trim()
        $counts = @{ New = 0; Same = 0; Differs = 0; Missing = 0; Invalid = 0 }
        foreach ($it in $plan.Items) {
            $counts[$it.Status]++
            $location = if ($it.Storage -eq 'database') { "database\$($it.Id)" } else { "$($it.Root)\$($it.RelPath)" }
            [void]$ui.ImportTable.Rows.Add((Get-StatusText $it.Status), $it.Title, $it.Id, $location, $it.Cwd)
        }
        $m = $plan.Manifest
        $ui.PkgInfo.Text = "来源主机: $($m.source_host)    导出时间: $($m.exported_at)    会话数: $($plan.Items.Count)    " +
            "新会话 $($counts.New) / 相同 $($counts.Same) / 内容不同 $($counts.Differs) / 有问题 $($counts.Missing + $counts.Invalid)"
        Write-UiLog "已读取备份包: $($plan.PackageDir)"
    } catch {
        Show-UiError $_.Exception.Message
    }
}

function Invoke-UiImport {
    $ui = $script:Ui
    $pkg = $ui.PkgBox.Text.Trim()
    if (-not $pkg) { Show-UiError '请先选择备份包目录。'; return }
    $previewPlan = $null
    try { $previewPlan = Get-ImportPlan $pkg $ui.HomeBox.Text.Trim() } catch { Show-UiError $_.Exception.Message; return }
    $hasDatabaseItems = @($previewPlan.Items | Where-Object { $_.Storage -eq 'database' }).Count -gt 0
    if ($hasDatabaseItems -and @(Get-CodexProcess).Count -gt 0) {
        Show-UiError '此备份包含数据库对话。请先完全退出 Codex（包括桌面应用、CLI 和 VS Code 扩展）再导入。'
        return
    }
    if (-not $ui.Quiet -and @(Get-CodexProcess).Count -gt 0) {
        $ans = [System.Windows.Forms.MessageBox]::Show($ui.Form,
            "检测到 Codex 正在运行。建议先完全退出 Codex 再导入，否则新会话可能不会显示或索引被覆盖。`r`n`r`n仍要继续导入吗？",
            'Codex 正在运行', 'YesNo', 'Warning')
        if ($ans -ne 'Yes') { return }
    }
    try {
        $ui.Form.Cursor = 'WaitCursor'
        $r = Invoke-Import -PackageDir $pkg -CodexHome $ui.HomeBox.Text.Trim() -Force:$ui.ForceCheck.Checked -Log { param($m) Write-UiLog $m }
        $ui.LastImport = $r
        Update-UiImportPreview
        Import-UiSessions
        if (-not $ui.Quiet) {
            $msg = "新导入 $($r.Copied) 个，覆盖 $($r.Replaced) 个，rollout 修复 $($r.Repaired) 个，相同跳过 $($r.Skipped) 个，内容不同未覆盖 $($r.Differs) 个。`r`n索引新增 $($r.IndexAdded) 行。`r`n`r`n请重新启动 Codex 查看导入的会话。"
            [void][System.Windows.Forms.MessageBox]::Show($ui.Form, $msg, '导入完成', 'OK', 'Information')
        }
    } catch {
        Show-UiError $_.Exception.Message
    } finally {
        $ui.Form.Cursor = 'Default'
    }
}

function New-SyncUi([string]$CodexHome, [string]$TargetDir, [string]$PackageDir) {
    Add-Type -AssemblyName System.Windows.Forms, System.Drawing
    [System.Windows.Forms.Application]::EnableVisualStyles()

    $ui = @{ Quiet = $false; Sessions = @{}; LastExport = $null; LastImport = $null }
    $script:Ui = $ui

    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'Codex 会话迁移工具'
    $form.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 9)
    $form.AutoScaleMode = 'Dpi'
    $form.Size = New-Object System.Drawing.Size(1150, 760)
    $form.MinimumSize = New-Object System.Drawing.Size(800, 500)
    $form.StartPosition = 'CenterScreen'
    $ui.Form = $form

    $root = New-UiTable -Rows 4 -FillRow 2
    $root.Padding = New-Object System.Windows.Forms.Padding(6)
    $form.Controls.Add($root)

    # --- 顶部：CODEX_HOME ---
    $top = New-UiFlow
    $top.Controls.Add((New-UiLabel 'CODEX_HOME'))
    $ui.HomeBox = New-UiTextBox 420 $CodexHome
    $top.Controls.Add($ui.HomeBox)
    $btnHome = New-UiButton '浏览...'
    $top.Controls.Add($btnHome)
    $btnReload = New-UiButton '重新加载'
    $top.Controls.Add($btnReload)
    $root.Controls.Add($top, 0, 0)

    # --- 警告条 ---
    $warn = New-UiFlow
    $warn.BackColor = [System.Drawing.Color]::FromArgb(255, 244, 206)
    $warnLabel = New-UiLabel '⚠ 检测到 Codex 正在运行：导出可以继续，但导入前请先完全退出 Codex（包括 CLI 和 VS Code 扩展）。'
    $warnLabel.ForeColor = [System.Drawing.Color]::FromArgb(140, 60, 0)
    $warn.Controls.Add($warnLabel)
    $btnRecheck = New-UiButton '重新检测'
    $warn.Controls.Add($btnRecheck)
    $btnKill = New-UiButton '结束 Codex 进程'
    $warn.Controls.Add($btnKill)
    $ui.WarnPanel = $warn
    $ui.WarnLabel = $warnLabel
    $root.Controls.Add($warn, 0, 1)

    # --- 选项卡 ---
    $tabs = New-Object System.Windows.Forms.TabControl
    $tabs.Dock = 'Fill'
    $root.Controls.Add($tabs, 0, 2)

    # ===== 导出页 =====
    $tabExport = New-Object System.Windows.Forms.TabPage
    $tabExport.Text = '  导出（来源电脑）  '
    $tabExport.Padding = New-Object System.Windows.Forms.Padding(4)
    [void]$tabs.TabPages.Add($tabExport)
    $ex = New-UiTable -Rows 4 -FillRow 1
    $tabExport.Controls.Add($ex)

    $filter = New-UiFlow
    $filter.Controls.Add((New-UiLabel '搜索名称'))
    $ui.SearchBox = New-UiTextBox 280
    $filter.Controls.Add($ui.SearchBox)
    $filter.Controls.Add((New-UiLabel '   修改日期 从'))
    $ui.DateFrom = New-Object System.Windows.Forms.DateTimePicker
    $ui.DateFrom.Format = 'Short'
    $ui.DateFrom.ShowCheckBox = $true
    $ui.DateFrom.Checked = $false
    $ui.DateFrom.Width = 130
    $filter.Controls.Add($ui.DateFrom)
    $filter.Controls.Add((New-UiLabel '到'))
    $ui.DateTo = New-Object System.Windows.Forms.DateTimePicker
    $ui.DateTo.Format = 'Short'
    $ui.DateTo.ShowCheckBox = $true
    $ui.DateTo.Checked = $false
    $ui.DateTo.Width = 130
    $filter.Controls.Add($ui.DateTo)
    $ui.ArchivedCheck = New-Object System.Windows.Forms.CheckBox
    $ui.ArchivedCheck.Text = '包含已归档会话'
    $ui.ArchivedCheck.AutoSize = $true
    $ui.ArchivedCheck.Margin = New-Object System.Windows.Forms.Padding(16, 6, 3, 0)
    $filter.Controls.Add($ui.ArchivedCheck)
    $ex.Controls.Add($filter, 0, 0)

    $dt = New-Object System.Data.DataTable
    [void]$dt.Columns.Add('Sel', [bool])
    [void]$dt.Columns.Add('LastWrite', [datetime])
    [void]$dt.Columns.Add('Title', [string])
    [void]$dt.Columns.Add('Cwd', [string])
    [void]$dt.Columns.Add('SizeKB', [double])
    [void]$dt.Columns.Add('Id', [string])
    [void]$dt.Columns.Add('Archived', [string])
    [void]$dt.Columns.Add('Key', [string])
    $view = New-Object System.Data.DataView($dt)
    $view.Sort = 'LastWrite DESC'
    $ui.ExportTable = $dt
    $ui.ExportView = $view

    $grid = New-UiGrid
    Add-UiGridColumn $grid 'Sel' '选择' 50 -CheckBox
    Add-UiGridColumn $grid 'LastWrite' '修改时间' 130 -Format 'yyyy-MM-dd HH:mm'
    Add-UiGridColumn $grid 'Title' '会话名称' 260 -Fill
    Add-UiGridColumn $grid 'Cwd' '工作目录' 260
    Add-UiGridColumn $grid 'SizeKB' '大小(KB)' 80
    Add-UiGridColumn $grid 'Id' '会话 ID' 270
    Add-UiGridColumn $grid 'Archived' '已归档' 60
    $grid.DataSource = $view
    $ui.ExportGrid = $grid
    $ex.Controls.Add($grid, 0, 1)

    $selRow = New-UiFlow
    $btnAll = New-UiButton '全选（当前显示）'
    $btnNone = New-UiButton '全不选'
    $btnInvert = New-UiButton '反选'
    $selRow.Controls.AddRange(@($btnAll, $btnNone, $btnInvert))
    $ui.CountLabel = New-UiLabel ''
    $ui.CountLabel.Margin = New-Object System.Windows.Forms.Padding(16, 7, 3, 0)
    $selRow.Controls.Add($ui.CountLabel)
    $selHint = New-UiLabel '（提示：选中多行后按空格键可批量勾选/取消）'
    $selHint.ForeColor = [System.Drawing.SystemColors]::GrayText
    $selRow.Controls.Add($selHint)
    $ex.Controls.Add($selRow, 0, 2)

    $outRow = New-UiFlow
    $outRow.Controls.Add((New-UiLabel '输出目录'))
    $ui.OutBox = New-UiTextBox 420 $TargetDir
    $outRow.Controls.Add($ui.OutBox)
    $btnOut = New-UiButton '浏览...'
    $outRow.Controls.Add($btnOut)
    $btnExport = New-UiButton '导出选中会话'
    $btnExport.Font = New-Object System.Drawing.Font($form.Font, [System.Drawing.FontStyle]::Bold)
    $outRow.Controls.Add($btnExport)
    $ui.OpenOutButton = New-UiButton '打开导出目录'
    $ui.OpenOutButton.Enabled = $false
    $outRow.Controls.Add($ui.OpenOutButton)
    $ex.Controls.Add($outRow, 0, 3)

    # ===== 导入页 =====
    $tabImport = New-Object System.Windows.Forms.TabPage
    $tabImport.Text = '  导入（目标电脑）  '
    $tabImport.Padding = New-Object System.Windows.Forms.Padding(4)
    [void]$tabs.TabPages.Add($tabImport)
    $im = New-UiTable -Rows 4 -FillRow 2
    $tabImport.Controls.Add($im)

    $pkgRow = New-UiFlow
    $pkgRow.Controls.Add((New-UiLabel '备份包目录'))
    $ui.PkgBox = New-UiTextBox 520 $PackageDir
    $pkgRow.Controls.Add($ui.PkgBox)
    $btnPkg = New-UiButton '浏览...'
    $pkgRow.Controls.Add($btnPkg)
    $btnPkgLoad = New-UiButton '读取'
    $pkgRow.Controls.Add($btnPkgLoad)
    $im.Controls.Add($pkgRow, 0, 0)

    $ui.PkgInfo = New-UiLabel ''
    $im.Controls.Add($ui.PkgInfo, 0, 1)

    $idt = New-Object System.Data.DataTable
    [void]$idt.Columns.Add('Status', [string])
    [void]$idt.Columns.Add('Title', [string])
    [void]$idt.Columns.Add('Id', [string])
    [void]$idt.Columns.Add('Path', [string])
    [void]$idt.Columns.Add('Cwd', [string])
    $ui.ImportTable = $idt
    $igrid = New-UiGrid
    Add-UiGridColumn $igrid 'Status' '状态' 130
    Add-UiGridColumn $igrid 'Title' '会话名称' 260 -Fill
    Add-UiGridColumn $igrid 'Id' '会话 ID' 270
    Add-UiGridColumn $igrid 'Path' '文件' 300
    Add-UiGridColumn $igrid 'Cwd' '工作目录' 220
    $igrid.DataSource = $idt
    $igrid.ReadOnly = $true
    $ui.ImportGrid = $igrid
    $im.Controls.Add($igrid, 0, 2)

    $actRow = New-UiFlow
    $ui.ForceCheck = New-Object System.Windows.Forms.CheckBox
    $ui.ForceCheck.Text = '覆盖「内容不同」的会话（相关文件和数据库自动备份）'
    $ui.ForceCheck.AutoSize = $true
    $ui.ForceCheck.Margin = New-Object System.Windows.Forms.Padding(3, 6, 12, 0)
    $actRow.Controls.Add($ui.ForceCheck)
    $btnImport = New-UiButton '导入到 CODEX_HOME'
    $btnImport.Font = New-Object System.Drawing.Font($form.Font, [System.Drawing.FontStyle]::Bold)
    $actRow.Controls.Add($btnImport)
    $im.Controls.Add($actRow, 0, 3)

    # --- 日志 ---
    $ui.LogBox = New-Object System.Windows.Forms.TextBox
    $ui.LogBox.Multiline = $true
    $ui.LogBox.ReadOnly = $true
    $ui.LogBox.ScrollBars = 'Vertical'
    $ui.LogBox.Dock = 'Fill'
    $ui.LogBox.Height = 130
    $ui.LogBox.BackColor = [System.Drawing.SystemColors]::Window
    $logHost = New-Object System.Windows.Forms.Panel
    $logHost.Dock = 'Fill'
    $logHost.Height = 130
    $logHost.Controls.Add($ui.LogBox)
    $root.Controls.Add($logHost, 0, 3)

    # --- 事件 ---
    $btnHome.Add_Click({
        $p = Select-UiFolder '选择 CODEX_HOME（通常是 %USERPROFILE%\.codex）' $script:Ui.HomeBox.Text
        if ($p) { $script:Ui.HomeBox.Text = $p; Import-UiSessions; Update-UiImportPreview }
    })
    $btnReload.Add_Click({ Import-UiSessions; Update-UiExportFilter; Update-UiCodexWarning })
    $btnRecheck.Add_Click({ Update-UiCodexWarning })
    $btnKill.Add_Click({
        try { Stop-UiCodexProcess } catch { Show-UiError $_.Exception.Message }
    })
    $ui.SearchBox.Add_TextChanged({ Update-UiExportFilter })
    $ui.DateFrom.Add_ValueChanged({ Update-UiExportFilter })
    $ui.DateTo.Add_ValueChanged({ Update-UiExportFilter })
    $ui.ArchivedCheck.Add_CheckedChanged({ Import-UiSessions; Update-UiExportFilter })
    $grid.Add_CurrentCellDirtyStateChanged({
        if ($script:Ui.ExportGrid.IsCurrentCellDirty) {
            [void]$script:Ui.ExportGrid.CommitEdit([System.Windows.Forms.DataGridViewDataErrorContexts]::Commit)
        }
    })
    $grid.Add_CellValueChanged({ Update-UiCount })
    $grid.Add_KeyDown({
        param($src, $e)
        if ($e.KeyCode -eq 'Space') {
            $g = $script:Ui.ExportGrid
            [void]$g.EndEdit()
            $rows = @($g.SelectedRows)
            if ($rows.Count -gt 0) {
                $target = -not (Test-UiRowChecked $rows[0].DataBoundItem.Row)
                foreach ($r in $rows) { $r.DataBoundItem.Row['Sel'] = $target }
                Update-UiCount
                $e.Handled = $true
                $e.SuppressKeyPress = $true
            }
        }
    })
    $btnAll.Add_Click({ Set-UiSelection 'All' })
    $btnNone.Add_Click({ Set-UiSelection 'None' })
    $btnInvert.Add_Click({ Set-UiSelection 'Invert' })
    $btnOut.Add_Click({
        $p = Select-UiFolder '选择导出包存放目录' $script:Ui.OutBox.Text
        if ($p) { $script:Ui.OutBox.Text = $p }
    })
    $btnExport.Add_Click({ Invoke-UiExport })
    $ui.OpenOutButton.Add_Click({
        if ($script:Ui.LastExport) { Start-Process explorer.exe -ArgumentList "`"$($script:Ui.LastExport)`"" }
    })
    $btnPkg.Add_Click({
        $init = if ($script:Ui.PkgBox.Text) { Split-Path -Parent $script:Ui.PkgBox.Text } else { $script:Ui.OutBox.Text }
        $p = Select-UiFolder '选择导出包目录（包含 manifest.json 的那一层）' $init
        if ($p) { $script:Ui.PkgBox.Text = $p; Update-UiImportPreview }
    })
    $btnPkgLoad.Add_Click({ Update-UiImportPreview })
    $btnImport.Add_Click({ Invoke-UiImport })
    $form.Add_Activated({ try { Update-UiCodexWarning } catch {} })

    Update-UiCodexWarning
    Import-UiSessions
    if ($PackageDir) { Update-UiImportPreview }
    return $ui
}

function Start-SyncGui([string]$CodexHome, [string]$TargetDir, [string]$PackageDir) {
    try {
        $ui = New-SyncUi -CodexHome $CodexHome -TargetDir $TargetDir -PackageDir $PackageDir
        [void]$ui.Form.ShowDialog()
    } catch {
        Add-Type -AssemblyName System.Windows.Forms
        [void][System.Windows.Forms.MessageBox]::Show("启动失败：$($_.Exception.Message)", 'Codex 会话迁移工具', 'OK', 'Error')
        throw
    } finally {
        Clear-SqliteReadSnapshots
    }
}

# ---------------------------------------------------------------------------
# 入口（被点源引用时不执行）
# ---------------------------------------------------------------------------

if ($MyInvocation.InvocationName -eq '.') { return }

switch ($Mode) {
    'Gui' {
        Start-SyncGui -CodexHome $CodexHome -TargetDir $TargetDir -PackageDir $PackageDir
    }
    'Export' {
        if (@(Get-CodexProcess).Count -gt 0) {
            Write-Warning '检测到 Codex 正在运行。导出可以继续，但正在进行中的会话可能不完整。'
        }
        $all = @(Get-SessionList $CodexHome -IncludeArchived:$IncludeArchived)
        if ($all.Count -eq 0) { Write-Host "没有找到 Codex Desktop 主对话（已排除 VS Code、来源不明和内部线程，$CodexHome）。"; exit 0 }

        $idList = @($Ids | ForEach-Object { $_ -split '[,;\s]+' } | Where-Object { $_ } | ForEach-Object { $_.ToLower() })
        $selected = $all
        if ($idList.Count -gt 0) {
            $selected = @($selected | Where-Object { $idList -contains $_.Id })
            $found = @($selected | ForEach-Object { $_.Id })
            foreach ($id in $idList) { if ($found -notcontains $id) { Write-Warning "未找到会话 ID: $id" } }
        }
        if ($Match) {
            $selected = @($selected | Where-Object { $_.Title.IndexOf($Match, [StringComparison]::OrdinalIgnoreCase) -ge 0 })
        }
        if ($idList.Count -eq 0 -and -not $Match) {
            $selected = @(Select-SessionsInteractive $all)
        }
        if ($selected.Count -eq 0) { Write-Host '没有选中任何会话，已取消。'; exit 0 }

        $r = Invoke-Export -Sessions $selected -CodexHome $CodexHome -TargetDir $TargetDir
        Write-Host "`n导出完成: $($r.OutDir)" -ForegroundColor Green
    }
    'Import' {
        if (-not $PackageDir) { throw '请用 -PackageDir 指定导出包目录（其中必须包含 manifest.json）。' }
        if (@(Get-CodexProcess).Count -gt 0 -and -not $Yes) {
            Write-Warning '检测到 Codex 正在运行。建议先完全退出 Codex 再导入。'
            $ans = Read-Host '仍要继续吗？(y/N)'
            if ($ans -notmatch '^[yY]') { Write-Host '已取消。'; exit 1 }
        }
        $r = Invoke-Import -PackageDir $PackageDir -CodexHome $CodexHome -Force:$Force
        if ($r.Differs -gt 0) {
            Write-Warning "有 $($r.Differs) 个会话已存在但内容不同，未覆盖。加 -Force 可覆盖（旧文件会自动备份）。"
        }
        Write-Host "`n导入完成。请重新启动 Codex 查看导入的会话。" -ForegroundColor Green
    }
}
Clear-SqliteReadSnapshots
