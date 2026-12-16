using System.ComponentModel;
using System.Diagnostics;
using System.Security.Principal;

namespace O365ComWrapper;

public static class Elevation
{
    public const string CallerOption = "--caller-sid";
    public static string CurrentSid()
    {
        using var identity = WindowsIdentity.GetCurrent();
        return identity.User?.Value ?? throw new UnauthorizedAccessException("Windows-Benutzerkennung nicht verfügbar.");
    }
    public static ProcessStartInfo Create(string executable, string[] arguments, string callerSid)
    {
        _ = new SecurityIdentifier(callerSid);
        if (arguments.Contains(CallerOption)) throw new ArgumentException("Die ursprüngliche Benutzerkennung wird beim UAC-Start automatisch gesetzt.");
        var start = new ProcessStartInfo(Path.GetFullPath(executable)) { UseShellExecute = true, Verb = "runas", WorkingDirectory = AppContext.BaseDirectory };
        foreach (var argument in arguments) start.ArgumentList.Add(argument);
        start.ArgumentList.Add(CallerOption); start.ArgumentList.Add(callerSid);
        return start;
    }
    public static int Run(ProcessStartInfo start, Func<ProcessStartInfo, int>? launch = null)
    {
        try
        {
            if (launch is not null) return launch(start);
            using var child = Process.Start(start) ?? throw new IOException("UAC-Start fehlgeschlagen.");
            child.WaitForExit(); return child.ExitCode;
        }
        catch (Win32Exception ex) when (ex.NativeErrorCode == 1223)
        { Console.Error.WriteLine("UAC abgebrochen; keine Registry-Änderungen ausgeführt."); return 3; }
    }
    public static (string[] PublicArguments, string? CallerSid) ExtractCaller(string[] arguments)
    {
        var index = Array.IndexOf(arguments, CallerOption);
        if (index < 0) return (arguments, null);
        if (index != arguments.Length - 2 || Array.LastIndexOf(arguments, CallerOption) != index)
            throw new ArgumentException("Ungültiger interner Benutzerkontext.");
        var sid = new SecurityIdentifier(arguments[index + 1]).Value;
        if (arguments[0] is not ("--register" or "--unregister" or "--restore" or "--resolve-registration"))
            throw new ArgumentException("Benutzerkontext nur für administrative Vorgänge/Registrierungsprüfung zulässig.");
        return (arguments[..index], sid);
    }
}
