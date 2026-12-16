namespace O365ComWrapper.Registry;

public sealed record RegistrationOutcome(string BackupId, bool AlreadyInstalled);

public sealed class RegistrationCoordinator(IRegistryStore machine, IRegistryStore user, IBackupRepository backups, string executable, Action<string, object?> audit)
{
    public const string OwnerName = "o365ComWrapper.BackupId";
    private static Address Owner(bool excel) => new(@"CLSID\" + RegistrationService.Clsid(excel) + @"\LocalServer32", OwnerName);
    public void CheckUserOverrides(bool excel)
    {
        var branches = new List<string> { RegistrationService.ProgId(excel), @"CLSID\" + RegistrationService.Clsid(excel) };
        if (excel) branches.Add(RegistrationService.VersionedExcelProgId);
        foreach (var key in branches)
            if (user.KeyExists(key)) throw new RegistryConflictException($"HKCU-Override vorhanden: {key}. Benutzerprofile werden nicht verändert.");
    }
    public void VerifyResolution(bool excel)
    {
        CheckUserOverrides(excel);
        CheckActivationConflicts(excel);
        var id = machine.Read(Owner(excel))?.Display ?? throw new RegistryConflictException("Eigene Besitzerkennung fehlt.");
        var expected = RegistrationService.Desired(excel, executable, id);
        var resolver = new EffectiveRegistration(machine, user);
        if (expected.Any(p => resolver.Read(p.Key) != p.Value)) throw new RegistryConflictException("Effektive Registry32-Auflösung entspricht nicht dieser Installation.");
    }
    public RegistrationOutcome Register(bool excel, bool takeover, Action? verifyClient = null)
    {
        CheckUserOverrides(excel);
        CheckActivationConflicts(excel);
        var transaction = new RegistryTransaction(machine);
        var active = backups.FindActive(excel ? "excel" : "diagnostic");
        var owner = machine.Read(Owner(excel));
        if (owner is not null)
        {
            if (active is not null && active != owner.Display) throw new RegistryConflictException("Besitzerkennung und Originalbackup-Journal widersprechen sich; zuerst --restore " + active);
            var original = backups.Load(owner.Display);
            RequireOwnership(original, excel);
            if (excel && original.SchemaVersion < RegistrationService.CurrentSchema)
                throw new RegistryConflictException("Excel-Testregistrierung aus 0.1.0/0.1.1 erkannt. Vor der CurVer-Erweiterung zuerst --restore " + original.Id + " ausführen; Originalbackup bleibt unverändert.");
            if (!transaction.IsInstalled(original)) throw new RegistryConflictException("Registrierung verändert; Originalbackup zuerst prüfen: " + original.Id);
            backups.Track(original);
            VerifyResolution(excel);
            verifyClient?.Invoke();
            return new(original.Id, true);
        }
        if (active is not null) throw new RegistryConflictException("Unterbrochene Installation erkannt; Originalbackup bleibt erhalten. Zuerst --restore " + active);
        var existingServer = machine.Read(new(@"CLSID\" + RegistrationService.Clsid(excel) + @"\LocalServer32", ""))?.Display;
        if (existingServer?.Contains("o365ComWrapper.exe", StringComparison.OrdinalIgnoreCase) == true)
            throw new RegistryConflictException("Wrapper-Pfad ohne verifizierbare Besitzerkennung/Journal erkannt. Originalbackup ermitteln und wiederherstellen; Wrapper-Zustand wird nicht als Original gesichert.");
        if ((excel || machine.KeyExists(RegistrationService.ProgId(excel)) || machine.KeyExists(@"CLSID\" + RegistrationService.Clsid(excel))) && !takeover)
            throw new RegistryConflictException("Übernahme erfordert --takeover-existing; Excel zusätzlich --excel.");
        var id = Guid.NewGuid().ToString("N");
        var originalState = transaction.Prepare(executable, excel ? "excel" : "diagnostic", RegistrationService.Desired(excel, executable, id), id) with { SchemaVersion = RegistrationService.CurrentSchema };
        var verified = backups.SaveVerified(originalState);
        if (BackupCodec.Encode(verified) != BackupCodec.Encode(originalState)) throw new InvalidDataException("Backup-Verifikation lieferte einen abweichenden Originalzustand.");
        backups.Track(verified); // Durable pointer exists before the first mutation, including process crashes.
        try
        {
            audit("Registry.Before", new { backupId = id, executable, excel, manifest = verified.Changes.Select(c => c.Address) });
            transaction.Apply(verified);
        }
        catch (Exception failure)
        {
            if (verified.Changes.All(c => machine.Read(c.Address) == c.Before) && verified.AbsentKeys.All(k => !machine.KeyExists(k)))
            {
                try { backups.ClearActive(verified); }
                catch (Exception cleanup) { throw new AggregateException("Vorgang fehlgeschlagen; Journalbereinigung unvollständig. Backup-ID " + id, failure, cleanup); }
            }
            throw;
        }
        try
        {
            VerifyResolution(excel);
            verifyClient?.Invoke();
            audit("Registry.After", new { backupId = id, installed = true });
        }
        catch (Exception failure)
        {
            try { transaction.Restore(verified); backups.ClearActive(verified); }
            catch (Exception rollback) { throw new AggregateException("Prüfung/Audit fehlgeschlagen und Rollback unvollständig; Backup-ID " + id, failure, rollback); }
            throw;
        }
        return new(id, false);
    }
    public void Restore(string id)
    {
        var backup = backups.Load(id);
        audit("Restore.Before", new { backupId = id });
        new RegistryTransaction(machine).Restore(backup);
        audit("Restore.After", new { backupId = id });
        backups.ClearActive(backup);
    }
    public void Unregister(bool excel)
    {
        var owner = machine.Read(Owner(excel)) ?? throw new RegistryConflictException("Keine eigene Registrierung gefunden.");
        var backup = backups.Load(owner.Display);
        RequireOwnership(backup, excel);
        if (!new RegistryTransaction(machine).IsInstalled(backup)) throw new RegistryConflictException("Eigentümerschaft oder Registrierung verändert. Backup-ID prüfen: " + backup.Id);
        Restore(backup.Id);
    }
    private void RequireOwnership(Backup backup, bool excel)
    {
        if (backup.Target != (excel ? "excel" : "diagnostic") || !string.Equals(backup.Executable, executable, StringComparison.OrdinalIgnoreCase))
            throw new RegistryConflictException("Backup gehört zu einer anderen Installation/einem anderen Ziel.");
    }
    private void CheckActivationConflicts(bool excel)
    {
        var classKey = @"CLSID\" + RegistrationService.Clsid(excel);
        foreach (var child in new[] { "InprocServer32", "TreatAs", "AutoTreatAs", "AutoConvertTo" })
            if (machine.KeyExists(classKey + "\\" + child))
                throw new RegistryConflictException($"{child} vorhanden; COM-Aktivierungsumleitung vor einer Übernahme separat untersuchen.");
        var appId = machine.Read(new(classKey, "AppID"))?.Display;
        if (appId is null) return;
        if (!Guid.TryParse(appId, out var guid)) throw new RegistryConflictException("Unbekannte AppID-Zuordnung; vor einer Übernahme separat untersuchen.");
        var appKey = @"AppID\" + guid.ToString("B").ToUpperInvariant();
        foreach (var name in new[] { "LocalService", "RunAs", "DllSurrogate", "RemoteServerName", "ActivateAtStorage" })
            if (machine.Read(new(appKey, name)) is not null || user.Read(new(appKey, name)) is not null)
                throw new RegistryConflictException($"AppID-Aktivierung über {name} vorhanden; Identität/Server nicht still überschreiben.");
    }
}
