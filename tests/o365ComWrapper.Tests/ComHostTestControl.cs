using System.Runtime.InteropServices;

internal static class ComHostTestControl
{
    private delegate bool EnumWindow(nint hwnd, nint parameter);
    [DllImport("user32.dll")] private static extern bool EnumWindows(EnumWindow callback, nint parameter);
    [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(nint hwnd, out uint process);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetWindowText(nint hwnd, System.Text.StringBuilder text, int length);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern nint FindWindowEx(nint parent, nint after, string? kind, string? title);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern nint SendMessage(nint hwnd, uint message, nint wParam, nint lParam);
    [DllImport("user32.dll")] private static extern bool PostMessage(nint hwnd, uint message, nint wParam, nint lParam);
    public static string Text(nint hwnd)
    {
        var buffer = new System.Text.StringBuilder(4096);
        GetWindowText(hwnd, buffer, buffer.Capacity); return buffer.ToString();
    }
    public static nint ProgressWindow(int processId)
    {
        nint found = 0;
        EnumWindows((hwnd, _) =>
        {
            GetWindowThreadProcessId(hwnd, out var owner);
            if (owner == processId && Text(hwnd) == "EMS-Export – o365ComWrapper") { found = hwnd; return false; }
            return true;
        }, 0);
        return found;
    }
    public static void Close(nint window) => PostMessage(window, 0x0010, 0, 0);
    [DllImport("kernel32.dll")] public static extern uint GetCurrentThreadId();
    [DllImport("user32.dll")] private static extern bool PostThreadMessage(uint thread, uint message, nuint wParam, nint lParam);
    public static void PostQuit(uint thread) => PostThreadMessage(thread, 0x0012, 0, 0);
}
