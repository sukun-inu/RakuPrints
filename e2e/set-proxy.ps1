# Windows のプロキシの設定を変える（e2e/test_in_app_update.py が使う）。何も渡さなければ、「使わない」に戻す。
#
# 「設定 → ネットワークとインターネット → プロキシ」で変えるのと同じ API を呼ぶ。レジストリに書くだけだと、WinHTTP が
# 見る場所（DefaultConnectionSettings）が変わらない。
#
# **runner の使い捨ての Windows でだけ動かす。** 手元のパソコンの設定は変えない（CI の外では止まる）。
param([string]$Server = "", [string]$Script = "")

$ErrorActionPreference = "Stop"
if ($env:GITHUB_ACTIONS -ne "true") { throw "this script changes the proxy settings of Windows; it only runs on a CI runner" }

Add-Type -TypeDefinition @"
using System;
using System.ComponentModel;
using System.Runtime.InteropServices;

public static class WindowsProxy {
    [StructLayout(LayoutKind.Sequential)]
    struct Option { public int Name; public Value Value; }

    [StructLayout(LayoutKind.Explicit)]
    struct Value { [FieldOffset(0)] public int Number; [FieldOffset(0)] public IntPtr Text; [FieldOffset(0)] public long Time; }

    [StructLayout(LayoutKind.Sequential)]
    struct List { public int Size; public IntPtr Connection; public int Count; public int Error; public IntPtr Options; }

    [DllImport("wininet.dll", SetLastError = true, CharSet = CharSet.Unicode, EntryPoint = "InternetSetOptionW")]
    static extern bool Set(IntPtr session, int option, ref List list, int size);

    [DllImport("wininet.dll", SetLastError = true, CharSet = CharSet.Unicode, EntryPoint = "InternetSetOptionW")]
    static extern bool Tell(IntPtr session, int option, IntPtr nothing, int size);

    public static void Use(string server, string script) {
        // INTERNET_PER_CONN_FLAGS: 直接 1、プロキシ 2、自動構成スクリプト 4。
        int flags = 1 | (server != "" ? 2 : 0) | (script != "" ? 4 : 0);
        var options = new[] {
            new Option { Name = 1, Value = new Value { Number = flags } },
            new Option { Name = 2, Value = new Value { Text = Marshal.StringToHGlobalUni(server) } },
            new Option { Name = 3, Value = new Value { Text = Marshal.StringToHGlobalUni("") } },
            new Option { Name = 4, Value = new Value { Text = Marshal.StringToHGlobalUni(script) } },
        };
        int each = Marshal.SizeOf(typeof(Option));
        var memory = Marshal.AllocHGlobal(each * options.Length);
        for (int i = 0; i < options.Length; i++) Marshal.StructureToPtr(options[i], memory + i * each, false);
        var list = new List { Size = Marshal.SizeOf(typeof(List)), Count = options.Length, Options = memory };
        // INTERNET_OPTION_PER_CONNECTION_OPTION・SETTINGS_CHANGED・REFRESH。
        if (!Set(IntPtr.Zero, 75, ref list, list.Size) || !Tell(IntPtr.Zero, 39, IntPtr.Zero, 0) || !Tell(IntPtr.Zero, 37, IntPtr.Zero, 0))
            throw new Win32Exception(Marshal.GetLastWin32Error());
    }
}
"@
[WindowsProxy]::Use($Server, $Script)
Write-Host "Windows now uses: server '$Server', script '$Script'"
