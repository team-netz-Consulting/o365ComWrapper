using System.Diagnostics;

namespace O365ComWrapper;

public static class LibreOfficeLauncher
{
    public static string? Find(LibreOfficeSettings settings, Func<string, bool>? exists = null)
    {
        exists ??= File.Exists;
        var configured = Settings.Resolve(settings.ExecutablePath);
        if (exists(configured)) return configured;
        foreach (var root in new[] { Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), Environment.GetEnvironmentVariable("ProgramW6432") })
            if (root is not null && exists(Path.Combine(root, "LibreOffice", "program", "soffice.exe"))) return Path.Combine(root, "LibreOffice", "program", "soffice.exe");
        return null;
    }
    public static ProcessStartInfo CreateStartInfo(string file, string executable)
    {
        if (!File.Exists(file) || !Path.GetExtension(file).Equals(".xlsx", StringComparison.OrdinalIgnoreCase)) throw new InvalidDataException("Nur fertiggestellte XLSX-Dateien können an Calc übergeben werden.");
        var start = new ProcessStartInfo(Path.GetFullPath(executable)) { UseShellExecute = false, WorkingDirectory = Path.GetDirectoryName(Path.GetFullPath(file))! };
        start.ArgumentList.Add("--calc"); start.ArgumentList.Add(Path.GetFullPath(file));
        return start;
    }
    public static void Open(string file, LibreOfficeSettings settings, Func<string, bool>? exists = null, Log? log = null)
    {
        try
        {
            var executable = Find(settings, exists);
            if (executable is null) throw new FileNotFoundException($"LibreOffice fehlt. Die fertige XLSX bleibt erhalten: {file}");
            using var process = Process.Start(CreateStartInfo(file, executable)) ?? throw new IOException($"Calc konnte nicht gestartet werden. XLSX: {file}");
            using var caller = Process.GetCurrentProcess();
            log?.Write("Calc.Start", new { outputPath = file, pid = process.Id,
                userSid = Elevation.CurrentSid(), session = caller.SessionId, elevated = Registry.Security.IsAdministrator() });
        }
        catch (Exception ex)
        {
            log?.Write("Calc.Failed", new { outputPath = file, ex.Message, hresult = ex.HResult });
            if (ex is FileNotFoundException) throw;
            throw new IOException($"Calc konnte nicht gestartet werden. Die fertige XLSX bleibt erhalten: {file}", ex);
        }
    }
}
