using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32.SafeHandles;

namespace O365ComWrapper.Registry;

public sealed record Address(string Key, string Name);
public sealed record RawValue(uint Type, string Data)
{
    public static RawValue Text(string value) => new(1, Convert.ToBase64String(Encoding.Unicode.GetBytes(value + '\0')));
    public string Display => Type is 1 or 2 ? Encoding.Unicode.GetString(Convert.FromBase64String(Data)).TrimEnd('\0') : $"type={Type}, bytes={Convert.FromBase64String(Data).Length}";
}
public interface IRegistryStore
{
    bool KeyExists(string key);
    RawValue? Read(Address address);
    void Set(Address address, RawValue? value);
    void DeleteEmptyKey(string key);
}

public sealed class NativeRegistry(bool user = false, bool view64 = false, string? userSid = null) : IRegistryStore
{
    private readonly nint hive = unchecked((nint)(int)(userSid is not null ? 0x80000003u : user ? 0x80000001u : 0x80000002u));
    private readonly int view = view64 ? 0x100 : 0x200;
    private string? testNamespace;
    private string Full(string key) => testNamespace is not null ? testNamespace + (key.Length == 0 ? "" : "\\" + key)
        : (userSid is null ? "" : new System.Security.Principal.SecurityIdentifier(userSid).Value + "\\") + @"Software\Classes\" + key;
    public static NativeRegistry CreateForIsolatedTests(string id)
    {
        if (Environment.GetEnvironmentVariable("O365COMWRAPPER_ISOLATED_TEST") != "1" || !Guid.TryParseExact(id, "N", out _))
            throw new InvalidOperationException("Native Registry-Tests erfordern einen explizit isolierten Testlauf und eine neue GUID.");
        return new(user: true) { testNamespace = @"Software\o365ComWrapper\Integration\" + id + @"\Classes" };
    }
    public void RemoveEmptyTestNamespace()
    {
        if (testNamespace is null) throw new InvalidOperationException("Keine isolierte Registry-Testinstanz.");
        DeleteEmptyKey("");
        var root = testNamespace[..testNamespace.LastIndexOf('\\')];
        var opened = RegOpenKeyEx(hive, root, 0, 1 | 8 | view, out var handle);
        if (opened is 2 or 3) { handle.Dispose(); return; }
        Check(opened);
        using (handle)
        {
            Check(RegQueryInfoKey(handle, 0, 0, 0, out var keys, 0, 0, out var values, 0, 0, 0, 0));
            if (keys != 0 || values != 0) throw new IOException("Privater Testschlüssel enthält fremde Einträge und bleibt erhalten.");
        }
        var code = RegDeleteKeyEx(hive, root, view, 0);
        if (code is not (2 or 3)) Check(code);
    }
    public static NativeRegistry ForCaller(string? callerSid)
    {
        if (callerSid is null || callerSid == Elevation.CurrentSid()) return new(true);
        var sid = new System.Security.Principal.SecurityIdentifier(callerSid).Value;
        var users = unchecked((nint)(int)0x80000003u);
        var code = RegOpenKeyEx(users, sid, 0, 1, out var handle);
        using (handle)
        {
            if (code is 2 or 3) throw new RegistryConflictException("Benutzerprofil des ursprünglichen Aufrufers ist nicht geladen. Als EMS-Benutzer erneut prüfen; kein Profil wird automatisch geladen.");
            Check(code);
        }
        return new(user: true, userSid: sid);
    }
    private SafeRegistryHandle? Open(string key, int access)
    {
        var code = RegOpenKeyEx(hive, Full(key), 0, access | view, out var handle);
        if (code is 2 or 3) { handle.Dispose(); return null; }
        Check(code); return handle;
    }
    public bool KeyExists(string key) { using var handle = Open(key, 1); return handle is not null; }
    public RawValue? Read(Address address)
    {
        using var handle = Open(address.Key, 1);
        if (handle is null) return null;
        uint size = 0;
        var code = RegQueryValueEx(handle, address.Name, 0, out var type, null, ref size);
        if (code == 2) return null;
        Check(code);
        if (size > 16 * 1024 * 1024) throw new IOException("Registry-Wert zu groß.");
        var data = new byte[size];
        Check(RegQueryValueEx(handle, address.Name, 0, out type, data, ref size));
        return new(type, Convert.ToBase64String(data, 0, (int)size));
    }
    public void Set(Address address, RawValue? value)
    {
        if (userSid is not null) throw new InvalidOperationException("Andere Benutzerprofile sind ausschließlich lesbar.");
        if (value is null)
        {
            using var existing = Open(address.Key, 2);
            if (existing is not null) { var code = RegDeleteValue(existing, address.Name); if (code != 2) Check(code); }
            return;
        }
        Check(RegCreateKeyEx(hive, Full(address.Key), 0, null, 0, 3 | view, 0, out var handle, out _));
        using (handle)
        {
            var data = Convert.FromBase64String(value.Data);
            Check(RegSetValueEx(handle, address.Name, 0, value.Type, data, data.Length));
        }
    }
    public void DeleteEmptyKey(string key)
    {
        if (userSid is not null) throw new InvalidOperationException("Andere Benutzerprofile sind ausschließlich lesbar.");
        using (var handle = Open(key, 1 | 8))
        {
            if (handle is null) return;
            Check(RegQueryInfoKey(handle, 0, 0, 0, out var subkeys, 0, 0, out var values, 0, 0, 0, 0));
            if (subkeys != 0 || values != 0) throw new IOException($"Schlüssel enthält spätere Einträge und bleibt erhalten: {key}");
        }
        var code = RegDeleteKeyEx(hive, Full(key), view, 0);
        if (code is not (2 or 3)) Check(code);
    }
    private static void Check(int result) { if (result != 0) throw new Win32Exception(result); }
    [DllImport("advapi32.dll", CharSet = CharSet.Unicode)] private static extern int RegOpenKeyEx(nint root, string key, int options, int access, out SafeRegistryHandle handle);
    [DllImport("advapi32.dll", CharSet = CharSet.Unicode)] private static extern int RegCreateKeyEx(nint root, string key, int reserved, string? cls, int options, int access, nint security, out SafeRegistryHandle handle, out int disposition);
    [DllImport("advapi32.dll", CharSet = CharSet.Unicode)] private static extern int RegQueryValueEx(SafeRegistryHandle key, string name, int reserved, out uint type, byte[]? data, ref uint size);
    [DllImport("advapi32.dll", CharSet = CharSet.Unicode)] private static extern int RegSetValueEx(SafeRegistryHandle key, string name, int reserved, uint type, byte[] data, int size);
    [DllImport("advapi32.dll", CharSet = CharSet.Unicode)] private static extern int RegDeleteValue(SafeRegistryHandle key, string name);
    [DllImport("advapi32.dll", CharSet = CharSet.Unicode)] private static extern int RegDeleteKeyEx(nint root, string key, int view, int reserved);
    [DllImport("advapi32.dll", CharSet = CharSet.Unicode)] private static extern int RegQueryInfoKey(SafeRegistryHandle key, nint cls, nint clsSize, nint reserved, out uint subkeys, nint maxSubkey, nint maxClass, out uint values, nint maxValueName, nint maxValue, nint security, nint modified);
}
