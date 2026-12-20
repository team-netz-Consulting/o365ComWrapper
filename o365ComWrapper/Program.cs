using System.ComponentModel;
using System.Diagnostics;
using System.IO.Compression;
using System.Runtime.InteropServices;
using O365ComWrapper.Com;
using O365ComWrapper.Conversion;
using O365ComWrapper.Registry;

namespace O365ComWrapper;

public static class Program
{
    [STAThread]
    public static int Main(string[] args)
    {
        NativeConsole.Prepare(args);
        Settings settings;
        try { settings = Settings.Load(); }
        catch (Exception ex) { Console.Error.WriteLine("Konfigurationsfehler: " + ex.Message); return 2; }
        var stage = 2;
        Log? log = null;
        try
        {
            var (publicArguments, callerSid) = Elevation.ExtractCaller(args);
            var (versionArguments, diagnosticExcelVersion) = DiagnosticArguments.ExtractExcelVersion(publicArguments);
            var (hostArguments, idleSeconds) = DiagnosticArguments.Extract(versionArguments);
            args = hostArguments;
            var embedding = args.Any(a => a.Equals("-Embedding", StringComparison.OrdinalIgnoreCase) || a.Equals("/Embedding", StringComparison.OrdinalIgnoreCase));
            var excel = args.Contains("--excel");
            if (embedding)
            {
                if (args.Any(a => !a.Equals("-Embedding", StringComparison.OrdinalIgnoreCase) && !a.Equals("/Embedding", StringComparison.OrdinalIgnoreCase) && !a.Equals("/automation", StringComparison.OrdinalIgnoreCase) && a != "--excel")) throw new ArgumentException("Ungültige COM-Startargumente.");
                stage = 7; log = new(settings.Logging);
                using var server = new DiagnosticServer(log, settings.Logging.IncludeCellValues, settings); server.Run(excel); return 0;
            }
            var command = args.FirstOrDefault() ?? "--interactive";
            ValidateArguments(command, args);
            var administrative = command is "--register" or "--unregister" or "--restore";
            if (administrative && !Security.IsAdministrator())
            {
                if (callerSid is not null) throw new ArgumentException("Interner Benutzerkontext darf nicht von einem nicht erhöhten Aufruf übernommen werden.");
                return Elevation.Run(Elevation.Create(Environment.ProcessPath ?? throw new IOException("EXE-Pfad unbekannt."), args, Elevation.CurrentSid()));
            }
            log = new(settings.Logging, administrative || command == "--resolve-registration" && Security.IsAdministrator());
            var registration = new RegistrationService(settings, log, callerSid);
            if (administrative)
            {
                stage = 5;
                Security.CreateProtected(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData), "o365ComWrapper", "Logs"));
            }
            using var administrativeLock = administrative ? new FileStream(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData), "o365ComWrapper", "registry-operation.lock"), FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None) : null;
            if (administrative) log.Write("Administrative.Start", new { command, excel, callerSid = callerSid ?? Elevation.CurrentSid(), elevatedSid = Elevation.CurrentSid() }, true);
            switch (command)
            {
                case "--interactive":
                    registration.Status();
                    var own = new NativeRegistry().Read(new(@"CLSID\" + RegistrationService.DiagnosticClsid + @"\LocalServer32", "o365ComWrapper.BackupId"));
                    return InstallationOffer.Run(own is not null, !Console.IsInputRedirected, Console.In, Console.Out, () => Main(["--register"]));
                case "--status": registration.Status(); return 0;
                case "--resolve-registration": stage = 4; registration.VerifyResolution(excel); return 0;
                case "--validate-settings": Console.WriteLine("Konfiguration gültig. LibreOffice: " + (LibreOfficeLauncher.Find(settings.LibreOffice) ?? "nicht gefunden")); return 0;
                case "--register": stage = 5; registration.Register(excel, args.Contains("--takeover-existing")); return 0;
                case "--unregister": stage = 5; registration.Unregister(excel); return 0;
                case "--restore": stage = 5; registration.Restore(args[1]); return 0;
                case "--convert":
                    stage = 6;
                    var result = Converter.Convert(args[1], settings.Conversion, log: log);
                    Console.WriteLine($"XLSX erstellt: {result.OutputPath}\n{result.Rows} Zeilen, {result.Columns} Spalten.");
                    log.Write("Conversion.Complete", result);
                    if (!args.Contains("--no-open") && (args.Contains("--open") || settings.LibreOffice.OpenAfterConversion))
                    {
                        LibreOfficeLauncher.Open(result.OutputPath, settings.LibreOffice, log: log);
                    }
                    return 0;
                case "--serve":
                    stage = 7;
                    using (var server = new DiagnosticServer(log, settings.Logging.IncludeCellValues, settings))
                        server.Run(excel, 600);
                    return 0;
                case "--diagnose":
                    stage = 7;
                    using (var server = new DiagnosticServer(log, settings.Logging.IncludeCellValues))
                        server.Run(excel, idleSeconds, mode: args.Contains("--allow-elevated-diagnostics") ? ComHostMode.ElevatedDiagnostics : ComHostMode.Diagnostics, diagnosticExcelVersion: diagnosticExcelVersion);
                    return 0;
                case "--probe": stage = 7; DiagnosticServer.Probe(excel); return 0;
                case "--diagnostic-package":
                    stage = 8; Package(args[1], args.Contains("--include-logs"), settings, registration); return 0;
                case "--help":
                    Console.WriteLine("Manueller EMS-Versionstest: --diagnose --excel --diagnostic-excel-version 16.0 [--allow-elevated-diagnostics]");
                    Console.WriteLine("EMS-TEXT-Export im aktuellen Benutzerkontext (auch Administrator): --serve --excel (XLSX/Calc, gemessener Teilumfang, keine vollständige Excel-API).");
                    Console.WriteLine("--status | --validate-settings | --register [--excel] [--takeover-existing] | --unregister [--excel] | --restore <backup-id> | --resolve-registration [--excel] | --convert <datei> [--open|--no-open] | --diagnose [--excel] [--allow-elevated-diagnostics] [--idle-timeout-seconds 1..3600] | --probe [--excel] | --diagnostic-package <zip> [--include-logs]"); return 0;
                default: throw new ArgumentException("Unbekannter Befehl. Siehe --help.");
            }
        }
        catch (Exception ex)
        {
            log?.Write("Operation.Failed", new { message = ex.Message, hresult = ex.HResult, stage });
            Console.Error.WriteLine(ex.Message);
            if (ex is RegistryConflictException) return 4;
            if (ex is UnauthorizedAccessException || ex is Win32Exception { NativeErrorCode: 1223 or 5 or 1314 }) return 3;
            return stage;
        }
    }
    private static void ValidateArguments(string command, string[] args)
    {
        var tail = args.Skip(1).ToArray();
        var allowed = command switch
        {
            "--register" => new[] { "--excel", "--takeover-existing" },
            "--diagnose" => ["--excel", "--allow-elevated-diagnostics"],
            "--unregister" or "--probe" or "--resolve-registration" or "--serve" => ["--excel"],
            "--convert" => ["--open", "--no-open"],
            "--diagnostic-package" => ["--include-logs"],
            _ => Array.Empty<string>()
        };
        if (command is "--convert" or "--restore" or "--diagnostic-package")
        {
            if (tail.Length == 0 || tail[0].StartsWith("--")) throw new ArgumentException("Dateipfad/Backup-ID fehlt.");
            tail = tail.Skip(1).ToArray();
        }
        if (tail.Distinct().Count() != tail.Length || tail.Any(a => !allowed.Contains(a))) throw new ArgumentException("Ungültige oder doppelte Argumente. Siehe --help.");
        if (tail.Contains("--open") && tail.Contains("--no-open")) throw new ArgumentException("--open und --no-open schließen sich aus.");
    }
    private static void Package(string destination, bool includeLogs, Settings settings, RegistrationService registration)
    {
        using var buffer = new StringWriter(); var original = Console.Out;
        try { Console.SetOut(buffer); registration.Status(); }
        finally { Console.SetOut(original); }
        using var stream = new FileStream(Path.GetFullPath(destination), FileMode.CreateNew, FileAccess.ReadWrite);
        using var zip = new ZipArchive(stream, ZipArchiveMode.Create);
        using (var writer = new StreamWriter(zip.CreateEntry("status.txt").Open())) writer.Write(buffer.ToString());
        using (var writer = new StreamWriter(zip.CreateEntry("settings.json").Open())) writer.Write(System.Text.Json.JsonSerializer.Serialize(settings, Settings.Json));
        if (includeLogs)
        {
            var dir = Settings.Resolve(settings.Logging.Directory);
            if (Directory.Exists(dir)) foreach (var path in Directory.EnumerateFiles(dir, "*.jsonl"))
            {
                using var input = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                using var output = zip.CreateEntry("logs/" + Path.GetFileName(path)).Open(); input.CopyTo(output);
            }
        }
        Console.WriteLine("Diagnosepaket erstellt: " + Path.GetFullPath(destination));
    }
}
