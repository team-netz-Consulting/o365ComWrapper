using System.Runtime.InteropServices;

internal static class ComHostTestControl
{
    [DllImport("kernel32.dll")] public static extern uint GetCurrentThreadId();
    [DllImport("user32.dll")] private static extern bool PostThreadMessage(uint thread, uint message, nuint wParam, nint lParam);
    public static void PostQuit(uint thread) => PostThreadMessage(thread, 0x0012, 0, 0);
}
