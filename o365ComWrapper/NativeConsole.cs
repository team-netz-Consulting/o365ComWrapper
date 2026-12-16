using System.Runtime.InteropServices;

namespace O365ComWrapper;

internal static class NativeConsole
{
    internal static bool IsAttached => GetConsoleWindow() != 0;

    internal static void Prepare(string[] args)
    {
        // WinExe prevents Windows/Terminal from opening a console before Main runs.
        // Automatic COM activation must never attach to or allocate a console.
        if (args.Any(a => a.Equals("-Embedding", StringComparison.OrdinalIgnoreCase) ||
            a.Equals("/Embedding", StringComparison.OrdinalIgnoreCase)) || IsAttached) return;

        // Manual CLI commands keep their parent console. Preserve redirected pipes/files
        // across AttachConsole/AllocConsole, before System.Console caches its streams.
        var redirected = new Dictionary<int, nint>();
        foreach (var id in new[] { -10, -11, -12 })
        {
            var handle = GetStdHandle(id);
            if (handle != 0 && handle != -1 && GetFileType(handle) is 1 or 3) redirected[id] = handle;
        }
        var attached = AttachConsole(uint.MaxValue);
        if (!attached && redirected.Count == 0) attached = AllocConsole();
        if (attached) foreach (var (id, handle) in redirected) SetStdHandle(id, handle);
    }

    [DllImport("kernel32.dll")] private static extern nint GetConsoleWindow();
    [DllImport("kernel32.dll")] private static extern nint GetStdHandle(int id);
    [DllImport("kernel32.dll")] private static extern uint GetFileType(nint handle);
    [DllImport("kernel32.dll")] [return: MarshalAs(UnmanagedType.Bool)] private static extern bool SetStdHandle(int id, nint handle);
    [DllImport("kernel32.dll")] [return: MarshalAs(UnmanagedType.Bool)] private static extern bool AttachConsole(uint processId);
    [DllImport("kernel32.dll")] [return: MarshalAs(UnmanagedType.Bool)] private static extern bool AllocConsole();
}
