using System.Globalization;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace O365ComWrapper;

public sealed class Settings
{
    public RegistrationSettings Registration { get; set; } = new();
    public ConversionSettings Conversion { get; set; } = new();
    public LibreOfficeSettings LibreOffice { get; set; } = new();
    public LogSettings Logging { get; set; } = new();
    public static readonly JsonSerializerOptions Json = new() { WriteIndented = true, UnmappedMemberHandling = JsonUnmappedMemberHandling.Disallow };
    public static Settings Load()
    {
        var settings = JsonSerializer.Deserialize<Settings>(File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "appsettings.json")), Json)
            ?? throw new InvalidDataException("Leere Konfiguration.");
        settings.Validate();
        return settings;
    }
    public void Validate()
    {
        if (Registration is null || Conversion is null || LibreOffice is null || Logging is null)
            throw new InvalidDataException("Konfigurationsabschnitt fehlt.");
        if (Registration.Scope != "LocalMachine" || Registration.RegistryView != "Registry32" || !Registration.RequireBackup)
            throw new InvalidDataException("Registrierung erfordert LocalMachine, Registry32 und RequireBackup=true.");
        if (!string.Equals(Resolve(Registration.BackupDirectory), Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData), "o365ComWrapper", "Backups"), StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException("BackupDirectory muss %ProgramData%\\o365ComWrapper\\Backups sein.");
        if (Conversion.Delimiter != "|" || Conversion.Encoding != "utf-16" || Conversion.Culture != "de-DE")
            throw new InvalidDataException("Unterstützt: Delimiter |, Encoding utf-16, Culture de-DE.");
        if (Conversion.MaxInputBytes is < 2 or > 1073741824 || Conversion.ReadinessTimeoutSeconds is < 1 or > 300 || Conversion.MaxColumnWidth is < 5 or > 255)
            throw new InvalidDataException("Ungültige Konvertierungslimits.");
        if (Conversion.ColumnTypes is null || Conversion.ColumnTypes.Any(p => !int.TryParse(p.Key, out var i) || i < 1 || i > 16384 || i.ToString(CultureInfo.InvariantCulture) != p.Key || p.Value is not ("Text" or "Decimal" or "Date" or "General")))
            throw new InvalidDataException("ColumnTypes: 1-basierte Spaltennummer => Text, Decimal, Date oder General.");
        if (Conversion.AllColumnsAsText && Conversion.ColumnTypes.Count > 0)
            throw new InvalidDataException("ColumnTypes erfordert AllColumnsAsText=false.");
        if (Logging.Level is not ("Information" or "Debug") || Logging.RetentionDays is < 1 or > 365 || Logging.MaxFileSizeMB is < 1 or > 100)
            throw new InvalidDataException("Ungültige Logging-Einstellungen.");
        _ = CultureInfo.GetCultureInfo(Conversion.Culture);
        foreach (var path in new[] { Conversion.AllowedInputDirectory, Conversion.OutputDirectory, Logging.Directory, LibreOffice.ExecutablePath })
            _ = Resolve(path);
    }
    public static string Resolve(string path)
    {
        if (string.IsNullOrWhiteSpace(path)) throw new InvalidDataException("Pfad fehlt.");
        var expanded = Environment.ExpandEnvironmentVariables(path);
        if (expanded.Contains('%')) throw new InvalidDataException("Nicht aufgelöste Umgebungsvariable im Pfad.");
        return Path.GetFullPath(expanded, AppContext.BaseDirectory);
    }
}
public sealed class RegistrationSettings
{
    public string Scope { get; set; } = "LocalMachine";
    public string RegistryView { get; set; } = "Registry32";
    public string BackupDirectory { get; set; } = @"%ProgramData%\o365ComWrapper\Backups";
    public bool RequireBackup { get; set; } = true;
}
public sealed class ConversionSettings
{
    public const string SessionInputDirectory = @"%TEMP%\EMS";
    public const string LegacyInputDirectory = @"%LOCALAPPDATA%\Temp\EMS";
    public string AllowedInputDirectory { get; set; } = SessionInputDirectory;
    public string[] ResolveAllowedInputDirectories()
    {
        var configured = AllowedInputDirectory.Replace('/', '\\').TrimEnd('\\');
        // Keep both known EMS locations for the standard templates, including existing installs.
        // An explicitly configured custom directory remains exclusive; never allow all of TEMP.
        var roots = new List<string> { Settings.Resolve(AllowedInputDirectory) };
        if (configured.Equals(SessionInputDirectory, StringComparison.OrdinalIgnoreCase) ||
            configured.Equals(LegacyInputDirectory, StringComparison.OrdinalIgnoreCase))
        {
            roots.Add(Settings.Resolve(SessionInputDirectory));
            roots.Add(Settings.Resolve(LegacyInputDirectory));
        }
        return roots.Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
    }
    public string Delimiter { get; set; } = "|";
    public string Encoding { get; set; } = "utf-16";
    public bool AllColumnsAsText { get; set; } = true;
    public Dictionary<string, string> ColumnTypes { get; set; } = new();
    public string Culture { get; set; } = "de-DE";
    public string OutputDirectory { get; set; } = @"%LOCALAPPDATA%\o365ComWrapper\Exports";
    public int ReadinessTimeoutSeconds { get; set; } = 15;
    public long MaxInputBytes { get; set; } = 52428800;
    public bool Header { get; set; } = true;
    public bool AutoFilter { get; set; } = true;
    public bool FreezeFirstRow { get; set; } = true;
    public int MaxColumnWidth { get; set; } = 60;
    public bool AutoFitColumns { get; set; } = true;
}
public sealed class LibreOfficeSettings
{
    public string ExecutablePath { get; set; } = @"C:\Program Files\LibreOffice\program\soffice.exe";
    public bool OpenAfterConversion { get; set; } = true;
}
public sealed class LogSettings
{
    public string Level { get; set; } = "Information";
    public string Directory { get; set; } = @"%LOCALAPPDATA%\o365ComWrapper\Logs";
    public int RetentionDays { get; set; } = 14;
    public int MaxFileSizeMB { get; set; } = 10;
    public bool IncludeCellValues { get; set; }
}
