namespace O365ComWrapper.Registry;

public sealed record RegistrationResolution(string ProgId, string? Clsid, string? LocalServer, string? InprocServer, string ProgIdScope, string ClassScope);

public sealed class EffectiveRegistration(IRegistryStore machine, IRegistryStore user)
{
    // HKCR merging is at registration-branch level, not a fallback for every missing value.
    // CLSID is a special merged container; an HKCU CLSID child shadows its HKLM counterpart.
    private IRegistryStore Select(string key)
    {
        var parts = key.Split('\\');
        var branch = parts[0].Equals("CLSID", StringComparison.OrdinalIgnoreCase) && parts.Length > 1 ? string.Join('\\', parts.Take(2)) : parts[0];
        return user.KeyExists(branch) ? user : machine;
    }
    public RawValue? Read(Address address) => Select(address.Key).Read(address);
    public RegistrationResolution Resolve(string progId)
    {
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var current = progId;
        while (seen.Add(current) && seen.Count <= 16)
        {
            var progStore = Select(current);
            var id = progStore.Read(new(current + @"\CLSID", ""))?.Display;
            if (Guid.TryParse(id, out var guid))
            {
                var classKey = @"CLSID\" + guid.ToString("B").ToUpperInvariant();
                var classStore = Select(classKey);
                return new(progId, guid.ToString("B").ToUpperInvariant(), classStore.Read(new(classKey + @"\LocalServer32", ""))?.Display,
                    classStore.Read(new(classKey + @"\InprocServer32", ""))?.Display, ReferenceEquals(progStore, user) ? "HKCU" : "HKLM", ReferenceEquals(classStore, user) ? "HKCU" : "HKLM");
            }
            var next = progStore.Read(new(current + @"\CurVer", ""))?.Display;
            if (string.IsNullOrWhiteSpace(next)) return new(progId, id, null, null, ReferenceEquals(progStore, user) ? "HKCU" : "HKLM", "(fehlt)");
            if (next.Contains('\\') || next.Contains('/')) throw new InvalidDataException("Ungültige CurVer-ProgID.");
            current = next;
        }
        throw new RegistryConflictException("Zyklische oder zu lange CurVer-Verkettung: " + progId);
    }
}
