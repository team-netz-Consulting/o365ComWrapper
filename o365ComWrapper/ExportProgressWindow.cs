using System.ComponentModel;
using System.Runtime.InteropServices;
using O365ComWrapper.Conversion;

namespace O365ComWrapper;

// A separate native message loop keeps the window responsive while the COM STA imports data.
// No Windows Desktop runtime is required by the self-contained x86 distribution.
public sealed class ExportProgressWindow : IProgress<ConversionProgress>, IDisposable
{
    private sealed record State(string Message, int? Percent, bool Error = false);
    private State state = new("EMS-Export wird vorbereitet …", null);
    private volatile bool stopping;
    private volatile bool closed;
    private readonly Thread thread;
    private readonly Log log;
    public bool IsClosed => closed || stopping;
    public bool HasVisibleError => !IsClosed && Volatile.Read(ref state).Error;

    public ExportProgressWindow(Log log)
    {
        this.log = log;
        thread = new Thread(Run) { IsBackground = true, Name = "EMS export progress" };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
    }

    public void Report(ConversionProgress value) => Volatile.Write(ref state, new(value.Message, value.Percent));
    public void Fail(string message) => Volatile.Write(ref state, new("Der Export konnte nicht abgeschlossen werden.\r\n" + message, null, true));
    public void Dispose() => stopping = true;

    private void Run()
    {
        nint window = 0;
        var className = "O365ExportProgress_" + Guid.NewGuid().ToString("N");
        var module = GetModuleHandle(null);
        WindowProc procedure = (hwnd, message, wParam, lParam) =>
        {
            if (message == 0x0010 || message == 0x0111 && (wParam & 0xffff) == 1)
            { DestroyWindow(hwnd); return 0; }
            if (message == 0x0002) { PostQuitMessage(0); return 0; }
            return DefWindowProc(hwnd, message, wParam, lParam);
        };
        try
        {
            // Per-monitor scaling is confined to this thread; the COM apartment is unchanged.
            SetThreadDpiAwarenessContext(new nint(-4));
            var controls = new CommonControls { Size = (uint)Marshal.SizeOf<CommonControls>(), Classes = 0x20 };
            if (!InitCommonControlsEx(ref controls)) throw new Win32Exception();
            var definition = new WindowClass { Size = (uint)Marshal.SizeOf<WindowClass>(), Procedure = Marshal.GetFunctionPointerForDelegate(procedure),
                Instance = module, Icon = LoadApplicationIcon(11, 12), SmallIcon = LoadApplicationIcon(49, 50),
                Cursor = LoadCursor(0, new nint(32512)), Background = new nint(16), ClassName = className };
            if (RegisterClassEx(ref definition) == 0) throw new Win32Exception();
            // WS_EX_TOPMOST keeps export progress visible above the calling application.
            window = CreateWindowEx(0x00000008, className, "EMS-Export – o365ComWrapper", 0x00C80000,
                unchecked((int)0x80000000), unchecked((int)0x80000000), 540, 270, 0, 0, module, 0);
            if (window == 0) throw new Win32Exception();
            var scale = GetDpiForWindow(window) / 96.0;
            int Px(int value) => (int)Math.Round(value * scale);
            SetWindowPos(window, 0, 0, 0, Px(540), Px(270), 0x16);
            nint Child(string kind, string text, uint style, int x, int y, int width, int height, nint id = 0)
            {
                var child = CreateWindowEx(0, kind, text, 0x50000000 | style, Px(x), Px(y), Px(width), Px(height), window, id, module, 0);
                if (child == 0) throw new Win32Exception();
                SendMessage(child, 0x0030, GetStockObject(17), 1);
                return child;
            }
            var label = Child("STATIC", "", 0, 20, 20, 480, 105);
            var bar = Child("msctls_progress32", "", 8, 20, 132, 480, 22);
            var button = Child("BUTTON", "Ausblenden", 0, 370, 175, 130, 30, 1);
            if (SetTimer(window, 1, 100, 0) == 0) throw new Win32Exception();
            State? displayed = null;
            void Update()
            {
                if (stopping) { DestroyWindow(window); return; }
                var next = Volatile.Read(ref state);
                if (next == displayed) return;
                var marquee = !next.Error && next.Percent is null;
                // The progress control needs PBS_MARQUEE only for indeterminate phases.
                SetWindowLong(bar, -16, 0x50000000 | (marquee ? 8 : 0));
                SendMessage(bar, 0x040A, marquee ? 1 : 0, 35);
                SendMessage(bar, 0x0410, next.Error ? 2 : 1, 0);
                if (next.Percent is int percent) SendMessage(bar, 0x0402, Math.Clamp(percent, 0, 100), 0);
                SetWindowText(label, next.Message + (next.Percent is int p ? $"\r\n{p} %" : ""));
                SetWindowText(button, next.Error ? "Schließen" : "Ausblenden");
                displayed = next;
            }
            Update();
            if (!stopping)
            {
                ShowWindow(window, 5); // SW_SHOW activates the window when it is first displayed.
                SetForegroundWindow(window);
                log.Write("Progress.Opened");
            }
            while (true)
            {
                var result = GetMessage(out var message, 0, 0, 0);
                if (result == -1) throw new Win32Exception();
                if (result == 0) break;
                if (message.Id == 0x0113) Update();
                TranslateMessage(ref message); DispatchMessage(ref message);
            }
        }
        catch (Exception ex) { log.Write("Progress.Unavailable", new { ex.Message }); }
        finally
        {
            if (window != 0) DestroyWindow(window);
            UnregisterClass(className, module);
            closed = true;
            log.Write("Progress.Closed");
            GC.KeepAlive(procedure);
        }
    }

    // The SDK embeds ApplicationIcon as native resource 32512 in the executable.
    // LR_SHARED lets Windows manage the handles for the window class lifetime.
    private static nint LoadApplicationIcon(int widthMetric, int heightMetric) =>
        LoadImage(GetModuleHandle(null), new nint(32512), 1,
            GetSystemMetrics(widthMetric), GetSystemMetrics(heightMetric), 0x8000);

    [UnmanagedFunctionPointer(CallingConvention.Winapi)] private delegate nint WindowProc(nint hwnd, uint message, nuint wParam, nint lParam);
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)] private struct WindowClass
    {
        public uint Size, Style; public nint Procedure; public int ClassExtra, WindowExtra;
        public nint Instance, Icon, Cursor, Background; public string? MenuName, ClassName; public nint SmallIcon;
    }
    [StructLayout(LayoutKind.Sequential)] private struct CommonControls { public uint Size, Classes; }
    [StructLayout(LayoutKind.Sequential)] private struct Message
    { public nint Hwnd; public uint Id; public nuint WParam; public nint LParam; public uint Time; public int X, Y; public uint Private; }
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode)] private static extern nint GetModuleHandle(string? name);
    [DllImport("comctl32.dll")] private static extern bool InitCommonControlsEx(ref CommonControls controls);
    [DllImport("gdi32.dll")] private static extern nint GetStockObject(int index);
    [DllImport("user32.dll")] private static extern nint SetThreadDpiAwarenessContext(nint context);
    [DllImport("user32.dll")] private static extern uint GetDpiForWindow(nint hwnd);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern ushort RegisterClassEx(ref WindowClass definition);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern bool UnregisterClass(string name, nint instance);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern nint CreateWindowEx(uint extended, string kind, string title, uint style, int x, int y, int width, int height, nint parent, nint menu, nint instance, nint parameter);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern nint DefWindowProc(nint hwnd, uint message, nuint wParam, nint lParam);
    [DllImport("user32.dll")] private static extern bool DestroyWindow(nint hwnd);
    [DllImport("user32.dll")] private static extern void PostQuitMessage(int code);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern nint LoadCursor(nint instance, nint name);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern nint LoadImage(nint instance, nint name, uint type, int width, int height, uint flags);
    [DllImport("user32.dll")] private static extern int GetSystemMetrics(int index);
    [DllImport("user32.dll")] private static extern bool ShowWindow(nint hwnd, int command);
    [DllImport("user32.dll")] private static extern bool SetForegroundWindow(nint hwnd);
    [DllImport("user32.dll")] private static extern bool SetWindowPos(nint hwnd, nint after, int x, int y, int width, int height, uint flags);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int SetWindowLong(nint hwnd, int index, int value);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern bool SetWindowText(nint hwnd, string text);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern nint SendMessage(nint hwnd, uint message, nint wParam, nint lParam);
    [DllImport("user32.dll")] private static extern nuint SetTimer(nint hwnd, nuint id, uint milliseconds, nint callback);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetMessage(out Message message, nint hwnd, uint min, uint max);
    [DllImport("user32.dll")] private static extern bool TranslateMessage(ref Message message);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern nint DispatchMessage(ref Message message);
}
