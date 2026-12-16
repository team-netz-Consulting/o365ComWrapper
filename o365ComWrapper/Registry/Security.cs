using System.Security.AccessControl;
using System.Security.Principal;
using O365ComWrapper.Conversion;

namespace O365ComWrapper.Registry;

public static class Security
{
    public static bool IsAdministrator()
    {
        using var identity = WindowsIdentity.GetCurrent();
        return new WindowsPrincipal(identity).IsInRole(WindowsBuiltInRole.Administrator);
    }
    public static void RequireProtected(string path)
    {
        Converter.RejectLinks(path);
        var current = path;
        // Include parents: a writable parent permits replacement of the protected child.
        while (current is not null)
        {
            FileSystemSecurity acl = File.Exists(current) ? new FileInfo(current).GetAccessControl() : new DirectoryInfo(current).GetAccessControl();
            ValidateDescriptor(acl, current, current == path);
            current = Path.GetDirectoryName(current);
        }
    }
    public static void ValidateDescriptor(FileSystemSecurity acl, string path, bool direct)
    {
        var owner = (SecurityIdentifier?)acl.GetOwner(typeof(SecurityIdentifier));
        if (owner is null || !Trusted(owner.Value)) throw new UnauthorizedAccessException($"Nicht administrativer Eigentümer: {path}");
        foreach (FileSystemAccessRule rule in acl.GetAccessRules(true, true, typeof(SecurityIdentifier)))
        {
            if ((rule.PropagationFlags & PropagationFlags.InheritOnly) != 0) continue;
            var write = FileSystemRights.Delete | FileSystemRights.DeleteSubdirectoriesAndFiles | FileSystemRights.ChangePermissions | FileSystemRights.TakeOwnership;
            if (direct) write |= FileSystemRights.Write;
            if (rule.AccessControlType == AccessControlType.Allow && (rule.FileSystemRights & write) != 0 && !Trusted(rule.IdentityReference.Value))
                throw new UnauthorizedAccessException($"Schreibzugriff für nicht privilegierte Identität auf {path}: {rule.IdentityReference.Value}");
        }
    }
    private static bool Trusted(string sid) => sid is "S-1-5-18" or "S-1-5-32-544" or "S-1-5-80-956008885-3418522649-1831038044-1853292631-2271478464";

    public static void CreateProtected(string path)
    {
        // Do not repair preexisting permissive/reparse directories silently.
        if (Directory.Exists(path)) { RequireProtected(path); return; }
        var parent = Path.GetDirectoryName(path) ?? throw new IOException("Kein Elternverzeichnis.");
        if (!Directory.Exists(parent)) CreateProtected(parent);
        // ProgramData itself permits creating children. New product directory gets an explicit ACL.
        if (!string.Equals(parent, Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData), StringComparison.OrdinalIgnoreCase)) RequireProtected(parent);
        var acl = new DirectorySecurity();
        acl.SetAccessRuleProtection(true, false);
        var admin = new SecurityIdentifier(WellKnownSidType.BuiltinAdministratorsSid, null);
        acl.SetOwner(admin);
        foreach (var sid in new[] { admin, new SecurityIdentifier(WellKnownSidType.LocalSystemSid, null) })
            acl.AddAccessRule(new FileSystemAccessRule(sid, FileSystemRights.FullControl, InheritanceFlags.ContainerInherit | InheritanceFlags.ObjectInherit, PropagationFlags.None, AccessControlType.Allow));
        new DirectoryInfo(path).Create(acl);
        RequireProtected(path);
    }
}
