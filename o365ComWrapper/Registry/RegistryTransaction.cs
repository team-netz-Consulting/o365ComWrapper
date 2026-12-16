using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

namespace O365ComWrapper.Registry;

public sealed record Change(Address Address, RawValue? Before, RawValue After);
public sealed record Backup(string Id, DateTimeOffset CreatedUtc, string Version, string Machine, string Scope, string View, string Executable, string Target, Change[] Changes, string[] AbsentKeys)
{
    // Missing in backups from 0.1.0/0.1.1: those manifests contain the original three values.
    public int SchemaVersion { get; init; } = 1;
}
public sealed record BackupEnvelope(string Payload, string Sha256);
public sealed class RegistryConflictException(string message) : Exception(message);

public static class BackupCodec
{
    public static string Encode(Backup backup)
    {
        var payload = JsonSerializer.Serialize(backup, Settings.Json);
        return JsonSerializer.Serialize(new BackupEnvelope(payload, Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(payload)))), Settings.Json);
    }
    public static Backup Decode(string content)
    {
        try
        {
            var envelope = JsonSerializer.Deserialize<BackupEnvelope>(content, Settings.Json) ?? throw new InvalidDataException("Backup fehlt.");
            if (envelope.Payload is null || envelope.Sha256 is null || Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(envelope.Payload))) != envelope.Sha256)
                throw new InvalidDataException("Backup-Prüfsumme falsch.");
            return JsonSerializer.Deserialize<Backup>(envelope.Payload, Settings.Json) ?? throw new InvalidDataException("Backupdaten fehlen.");
        }
        catch (JsonException ex) { throw new InvalidDataException("Backup ist kein gültiges JSON.", ex); }
    }
}

public sealed class RegistryTransaction(IRegistryStore store)
{
    public Backup Prepare(string exe, string target, IReadOnlyDictionary<Address, RawValue> desired, string? id = null)
    {
        var absent = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var address in desired.Keys)
        {
            for (var key = address.Key; key.Contains('\\'); key = key[..key.LastIndexOf('\\')])
                if (!store.KeyExists(key)) absent.Add(key);
            var top = address.Key.Split('\\')[0];
            if (!store.KeyExists(top)) absent.Add(top);
        }
        return new(id ?? Guid.NewGuid().ToString("N"), DateTimeOffset.UtcNow, ProductInfo.Version, Environment.MachineName, "LocalMachine", "Registry32", exe, target,
            desired.Select(pair => new Change(pair.Key, store.Read(pair.Key), pair.Value)).ToArray(), absent.OrderByDescending(x => x.Count(c => c == '\\')).ToArray());
    }
    public bool IsInstalled(Backup backup) => backup.Changes.All(c => store.Read(c.Address) == c.After);
    public void Apply(Backup backup)
    {
        if (backup.Changes.Any(c => store.Read(c.Address) != c.Before)) throw new RegistryConflictException("Registry wurde seit der Sicherung geändert.");
        var attempted = new List<Change>();
        try
        {
            foreach (var change in backup.Changes)
            {
                attempted.Add(change);
                store.Set(change.Address, change.After);
                if (store.Read(change.Address) != change.After) throw new IOException("Registry-Verifikation fehlgeschlagen.");
            }
        }
        catch (Exception original)
        {
            var failures = new List<Exception>();
            foreach (var change in attempted.AsEnumerable().Reverse())
                try
                {
                    var current = store.Read(change.Address);
                    if (current == change.After) store.Set(change.Address, change.Before);
                    else if (current != change.Before) throw new RegistryConflictException($"Rollbackkonflikt: {change.Address}");
                }
                catch (Exception ex) { failures.Add(ex); }
            foreach (var key in backup.AbsentKeys) try { store.DeleteEmptyKey(key); } catch (Exception ex) { failures.Add(ex); }
            if (failures.Count > 0) throw new AggregateException("Rollback unvollständig; Backup-ID " + backup.Id, new[] { original }.Concat(failures));
            throw;
        }
    }
    public void Restore(Backup backup)
    {
        // A resumed restore accepts already restored entries, but never unrelated changes.
        foreach (var change in backup.Changes)
        {
            var current = store.Read(change.Address);
            if (current != change.After && current != change.Before)
                throw new RegistryConflictException($"Fremdänderung: {change.Address.Key} [{change.Address.Name}]. Backup {backup.Id} manuell prüfen; nichts überschrieben.");
        }
        foreach (var change in backup.Changes.Reverse())
        {
            if (store.Read(change.Address) == change.Before) continue;
            if (store.Read(change.Address) != change.After) throw new RegistryConflictException("Registry während Restore geändert.");
            store.Set(change.Address, change.Before);
            if (store.Read(change.Address) != change.Before) throw new IOException("Restore-Verifikation fehlgeschlagen; erneut mit derselben Backup-ID ausführen.");
        }
        foreach (var key in backup.AbsentKeys) store.DeleteEmptyKey(key);
    }
}
