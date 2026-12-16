using System.Diagnostics;

namespace O365ComWrapper.Registry;

public sealed class RegistrationService(Settings settings, Log log, string? callerSid = null)
{
    public const string DiagnosticClsid = "{EB855E4D-55DC-4BB9-AD97-DAD1339A7F87}";
    public const string ExcelClsid = "{00024500-0000-0000-C000-000000000046}";
    public const string DiagnosticProgId = "o365ComWrapper.Diagnostic";
    public const string VersionedExcelProgId = "Excel.Application.16";
    public const int CurrentSchema = 2;
    private readonly NativeRegistry store = new();
    public static string ProgId(bool excel) => excel ? "Excel.Application" : DiagnosticProgId;
    public static string Clsid(bool excel) => excel ? ExcelClsid : DiagnosticClsid;
    public static Dictionary<Address, RawValue> Desired(bool excel, string exe, string id, int schemaVersion = CurrentSchema)
    {
        if (schemaVersion is not (1 or CurrentSchema)) throw new InvalidDataException("Unbekanntes Registrierungsschema.");
        var values = new Dictionary<Address, RawValue>
        {
            [new(ProgId(excel) + @"\CLSID", "")] = RawValue.Text(Clsid(excel)),
            [new(@"CLSID\" + Clsid(excel) + @"\LocalServer32", "")] = RawValue.Text($"\"{exe}\" -Embedding" + (excel ? " --excel" : "")),
            [new(@"CLSID\" + Clsid(excel) + @"\LocalServer32", RegistrationCoordinator.OwnerName)] = RawValue.Text(id)
        };
        if (excel && schemaVersion >= 2)
        {
            values[new(@"Excel.Application\CurVer", "")] = RawValue.Text(VersionedExcelProgId);
            values[new(VersionedExcelProgId + @"\CLSID", "")] = RawValue.Text(ExcelClsid);
        }
        return values;
    }
    private string Executable => Environment.ProcessPath ?? throw new IOException("EXE-Pfad unbekannt.");
    private RegistrationCoordinator Coordinator() => new(store, NativeRegistry.ForCaller(callerSid), new FileBackupRepository(Settings.Resolve(settings.Registration.BackupDirectory)), Executable,
        (name, data) => log.Write(name, data, true));
    public void Status()
    {
        Console.WriteLine($"o365ComWrapper {ProductInfo.Version} | Prozess {IntPtr.Size * 8} Bit | EXE: {Executable}");
        Console.WriteLine("Schreibziel: HKLM / Registry32; HKCU wird nicht verändert.");
        var views = Environment.Is64BitOperatingSystem ? new[] { false, true } : new[] { false };
        foreach (var user in new[] { true, false }) foreach (var view64 in views)
        {
            var reader = new NativeRegistry(user, view64);
            foreach (var key in new[] { @"Excel.Application\CLSID", @"Excel.Application\CurVer", VersionedExcelProgId + @"\CLSID", @"CLSID\" + ExcelClsid + @"\LocalServer32", @"CLSID\" + ExcelClsid + @"\InprocServer32", DiagnosticProgId + @"\CLSID", @"CLSID\" + DiagnosticClsid + @"\LocalServer32" })
                Console.WriteLine($"{(user ? "HKCU" : "HKLM")} / Registry{(view64 ? 64 : 32)} / {key}: {reader.Read(new(key, ""))?.Display ?? "(kein Standardwert)"}");
        }
        var resolver = new EffectiveRegistration(store, NativeRegistry.ForCaller(callerSid));
        foreach (var progId in new[] { "Excel.Application", DiagnosticProgId })
        {
            var resolved = resolver.Resolve(progId);
            Console.WriteLine($"Effektiv Registry32: {progId} [{resolved.ProgIdScope}] => {resolved.Clsid ?? "(fehlt)"} [{resolved.ClassScope}] => {resolved.LocalServer ?? "(kein lokaler EXE-Server)"}");
        }
        Console.WriteLine($"Benutzerkontext: {callerSid ?? Elevation.CurrentSid()}. HKCU-Zweige können HKLM verdecken; andere Sitzungen separat prüfen.");
        Console.WriteLine($"Eingabe: {string.Join("; ", settings.Conversion.ResolveAllowedInputDirectories())}\nAusgabe: {Settings.Resolve(settings.Conversion.OutputDirectory)}\nBackups: {Settings.Resolve(settings.Registration.BackupDirectory)}\nLogs: {Settings.Resolve(settings.Logging.Directory)}");
        Console.WriteLine("LibreOffice: " + (LibreOfficeLauncher.Find(settings.LibreOffice) ?? "nicht gefunden"));
        Console.WriteLine("Diagnose installieren: --register | EMS-Testübernahme: --register --excel --takeover-existing");
        Console.WriteLine("Begrenzter EMS-TEXT-Export: --serve --excel im aktuellen Benutzerkontext, auch Administrator. Diagnose ohne Export: --diagnose. Kein abgenommener vollständiger Excel-Ersatz.");
    }
    public void Register(bool excel, bool takeover)
    {
        RequireAdministrator();
        var exe = Executable;
        var programFilesDirectory = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86);
        if (string.IsNullOrEmpty(programFilesDirectory)) programFilesDirectory = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);
        var programFiles = programFilesDirectory.TrimEnd('\\') + "\\";
        if (!Path.GetFileName(exe).Equals("o365ComWrapper.exe", StringComparison.OrdinalIgnoreCase) || !exe.StartsWith(programFiles, StringComparison.OrdinalIgnoreCase))
            throw new UnauthorizedAccessException("Veröffentlichte o365ComWrapper.exe zuerst unter Program Files (x86) installieren.");
        Security.RequireProtected(exe);
        Security.RequireProtected(Path.Combine(AppContext.BaseDirectory, "appsettings.json"));
        // Check the elevated account too; never ignore its potentially conflicting overrides.
        if (callerSid is not null && callerSid != Elevation.CurrentSid())
            new RegistrationCoordinator(store, new NativeRegistry(true), new FileBackupRepository(Settings.Resolve(settings.Registration.BackupDirectory)), exe, (_, _) => { }).CheckUserOverrides(excel);
        var outcome = Coordinator().Register(excel, takeover, () => VerifyInSeparateClient(excel));
        Console.WriteLine($"{(outcome.AlreadyInstalled ? "Bereits registriert" : "Registriert")}. Originalbackup: {outcome.BackupId}. Effektive Auflösung in separatem 32-Bit-Prozess geprüft; Aktivierung mit --probe im EMS-Benutzerkontext testen.");
    }
    public void VerifyResolution(bool excel)
    {
        if (IntPtr.Size != 4) throw new InvalidOperationException("Die Registrierungsprüfung muss im x86-Prozess laufen.");
        Coordinator().VerifyResolution(excel);
        Console.WriteLine("Effektive Registry32-Auflösung und Besitzerkennung stimmen mit dieser EXE überein.");
    }
    private void VerifyInSeparateClient(bool excel)
    {
        var start = new ProcessStartInfo(Executable) { UseShellExecute = false, CreateNoWindow = true };
        start.ArgumentList.Add("--resolve-registration");
        if (excel) start.ArgumentList.Add("--excel");
        if (callerSid is not null) { start.ArgumentList.Add(Elevation.CallerOption); start.ArgumentList.Add(callerSid); }
        using var child = Process.Start(start) ?? throw new IOException("32-Bit-Registrierungsprüfung konnte nicht gestartet werden.");
        if (!child.WaitForExit(15000)) { child.Kill(); child.WaitForExit(); throw new IOException("32-Bit-Registrierungsprüfung hat das Zeitlimit überschritten."); }
        if (child.ExitCode != 0) throw new RegistryConflictException("32-Bit-Registrierungsprüfung fehlgeschlagen; Registrierung wird zurückgerollt.");
    }
    public void Restore(string id) { RequireAdministrator(); Coordinator().Restore(id); Console.WriteLine("Originalzustand wiederhergestellt: " + id); }
    public void Unregister(bool excel) { RequireAdministrator(); Coordinator().Unregister(excel); Console.WriteLine("Eigene Registrierung entfernt und Originalzustand wiederhergestellt."); }
    private static void RequireAdministrator() { if (!Security.IsAdministrator()) throw new UnauthorizedAccessException("Administratorrechte erforderlich."); }
}
