using System.Text;

namespace O365ComWrapper.Registry;

public interface IBackupRepository
{
    Backup SaveVerified(Backup backup);
    Backup Load(string id);
    string? FindActive(string target);
    void Track(Backup backup);
    void ClearActive(Backup backup);
}
public sealed record ActiveInstallation(string Target, string BackupId, string Machine);

public sealed class FileBackupRepository : IBackupRepository
{
    private readonly string directory;
    private readonly Action<string> protectDirectory;
    private readonly Action<string> requireProtected;
    public FileBackupRepository(string directory) : this(directory, Security.CreateProtected, Security.RequireProtected) { }
    // Explicit injection is for tests; CLI always uses the protected production constructor.
    public FileBackupRepository(string directory, Action<string> protectDirectory, Action<string> requireProtected)
    { this.directory = Path.GetFullPath(directory); this.protectDirectory = protectDirectory; this.requireProtected = requireProtected; }
    private string PathFor(string id)
    {
        if (!Guid.TryParseExact(id, "N", out _)) throw new InvalidDataException("Backup-ID muss eine GUID ohne Bindestriche sein.");
        return Path.Combine(directory, id + ".json");
    }
    public Backup SaveVerified(Backup backup)
    {
        Validate(backup, backup.Id);
        protectDirectory(directory);
        var path = PathFor(backup.Id);
        using (var stream = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None))
        {
            var bytes = Encoding.UTF8.GetBytes(BackupCodec.Encode(backup));
            stream.Write(bytes); stream.Flush(true);
        }
        var verified = Load(backup.Id);
        if (BackupCodec.Encode(verified) != BackupCodec.Encode(backup)) throw new InvalidDataException("Gespeichertes Backup stimmt nicht mit dem Original überein.");
        return verified;
    }
    public Backup Load(string id)
    {
        var path = PathFor(id);
        requireProtected(path);
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        if (stream.Length > 128L * 1024 * 1024) throw new InvalidDataException("Backup überschreitet das Größenlimit.");
        using var reader = new StreamReader(stream, Encoding.UTF8, true);
        var backup = BackupCodec.Decode(reader.ReadToEnd());
        Validate(backup, id);
        return backup;
    }
    private string ActivePath(string target)
    {
        if (target is not ("excel" or "diagnostic")) throw new InvalidDataException("Unbekanntes Installationsziel.");
        return Path.Combine(directory, ".active-" + target + ".json");
    }
    public string? FindActive(string target)
    {
        var path = ActivePath(target);
        if (!File.Exists(path)) return null;
        requireProtected(path);
        if (new FileInfo(path).Length > 4096) throw new InvalidDataException("Installationsjournal ist zu groß.");
        ActiveInstallation active;
        try { active = System.Text.Json.JsonSerializer.Deserialize<ActiveInstallation>(File.ReadAllText(path), Settings.Json) ?? throw new InvalidDataException("Installationsjournal fehlt."); }
        catch (System.Text.Json.JsonException ex) { throw new InvalidDataException("Installationsjournal ist beschädigt; Originalbackup vor Änderungen prüfen.", ex); }
        if (active.Target != target || active.Machine != Environment.MachineName || Load(active.BackupId).Target != target)
            throw new InvalidDataException("Installationsjournal passt nicht zum Originalbackup.");
        return active.BackupId;
    }
    public void Track(Backup backup)
    {
        var existing = FindActive(backup.Target);
        if (existing is not null)
        {
            if (existing != backup.Id) throw new RegistryConflictException("Anderes Originalbackup ist noch aktiv: " + existing);
            return;
        }
        var path = ActivePath(backup.Target);
        var temporary = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
        try
        {
            using (var stream = new FileStream(temporary, FileMode.CreateNew, FileAccess.Write, FileShare.None))
            {
                var bytes = Encoding.UTF8.GetBytes(System.Text.Json.JsonSerializer.Serialize(new ActiveInstallation(backup.Target, backup.Id, Environment.MachineName), Settings.Json));
                stream.Write(bytes); stream.Flush(true);
            }
            File.Move(temporary, path, false);
            if (FindActive(backup.Target) != backup.Id) throw new InvalidDataException("Installationsjournal konnte nicht verifiziert werden.");
        }
        finally { if (File.Exists(temporary)) File.Delete(temporary); }
    }
    public void ClearActive(Backup backup)
    {
        var active = FindActive(backup.Target);
        if (active is null) return;
        if (active != backup.Id) throw new RegistryConflictException("Installationsjournal verweist auf ein anderes Backup; nicht gelöscht.");
        File.Delete(ActivePath(backup.Target));
    }
    public static void Validate(Backup backup, string id)
    {
        if (!Guid.TryParseExact(id, "N", out _) || backup.Id != id || backup.Machine != Environment.MachineName
            || backup.Scope != "LocalMachine" || backup.View != "Registry32" || backup.Target is not ("excel" or "diagnostic") || backup.SchemaVersion is not (1 or RegistrationService.CurrentSchema)
            || backup.CreatedUtc == default || backup.CreatedUtc.Offset != TimeSpan.Zero || string.IsNullOrWhiteSpace(backup.Version)
            || string.IsNullOrWhiteSpace(backup.Executable) || !Path.IsPathFullyQualified(backup.Executable) || backup.Changes is null || backup.AbsentKeys is null)
            throw new InvalidDataException("Backup-Metadaten passen nicht zu diesem Rechner/Ziel.");
        if (backup.Changes.Any(c => c is null || c.Address is null || c.After is null)) throw new InvalidDataException("Unvollständiges Änderungsmanifest.");
        var desired = RegistrationService.Desired(backup.Target == "excel", backup.Executable, backup.Id, backup.SchemaVersion);
        if (backup.Changes.Length != desired.Count || backup.Changes.Select(c => c.Address).Distinct().Count() != desired.Count
            || backup.Changes.Any(c => !desired.TryGetValue(c.Address, out var value) || value != c.After))
            throw new InvalidDataException("Ungültiges Änderungsmanifest.");
        var allowedKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var address in desired.Keys)
            for (var key = address.Key; ; key = key[..key.LastIndexOf('\\')]) { allowedKeys.Add(key); if (!key.Contains('\\')) break; }
        if (backup.AbsentKeys.Any(k => !allowedKeys.Contains(k)) || backup.AbsentKeys.Distinct(StringComparer.OrdinalIgnoreCase).Count() != backup.AbsentKeys.Length)
            throw new InvalidDataException("Ungültige Schlüssel im Backup.");
        foreach (var change in backup.Changes)
        {
            if (change.Before is not null) _ = Convert.FromBase64String(change.Before.Data);
            _ = Convert.FromBase64String(change.After.Data);
        }
    }
}
