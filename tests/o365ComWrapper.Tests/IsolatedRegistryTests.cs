using System.Text;
using O365ComWrapper.Registry;

internal static class IsolatedRegistryTests
{
    public static int Run(string root)
    {
        if (Environment.GetEnvironmentVariable("O365COMWRAPPER_ISOLATED_TEST") != "1")
        { Console.Error.WriteLine("Nur opt-in auf isoliertem Windows-Testsystem ausführen."); return 2; }
        var id = Guid.NewGuid().ToString("N");
        var store = NativeRegistry.CreateForIsolatedTests(id);
        Console.WriteLine(@"Native Tests ausschließlich unter HKCU\Software\o365ComWrapper\Integration\" + id);
        var key = @"CLSID\{EB855E4D-55DC-4BB9-AD97-DAD1339A7F87}\LocalServer32";
        var address = new Address(key, "");
        try
        {
            var desired = new Dictionary<Address, RawValue> { [address] = RawValue.Text("wrapper.exe") };
            var transaction = new RegistryTransaction(store);
            var initial = transaction.Prepare(@"C:\isolated\o365ComWrapper.exe", "diagnostic", desired);
            transaction.Apply(initial);
            if (store.Read(address) != desired[address]) throw new IOException("Native Schreib-/Leseprüfung fehlgeschlagen.");
            transaction.Restore(initial);
            if (store.KeyExists(key)) throw new IOException("Neu angelegte Schlüssel wurden nicht entfernt.");
            foreach (var original in new[]
            {
                new RawValue(3, Convert.ToBase64String(new byte[] { 0, 1, 0, 255 })),
                new RawValue(4, Convert.ToBase64String(BitConverter.GetBytes(0x12345678))),
                new RawValue(7, Convert.ToBase64String(Encoding.Unicode.GetBytes("one\0two\0\0"))),
                new RawValue(11, Convert.ToBase64String(BitConverter.GetBytes(123456789012345L)))
            })
            {
                store.Set(address, original);
                var backup = BackupCodec.Decode(BackupCodec.Encode(transaction.Prepare(@"C:\isolated\o365ComWrapper.exe", "diagnostic", desired)));
                transaction.Apply(backup); transaction.Restore(backup);
                if (store.Read(address) != original) throw new IOException("Nativer Werttyp/Rohdaten nach Restore verändert.");
                store.Set(address, null);
            }
            // Remove only this run's known empty test keys, never an Office or shared parent branch.
            foreach (var branch in new[] { key, @"CLSID\{EB855E4D-55DC-4BB9-AD97-DAD1339A7F87}", "CLSID" }) store.DeleteEmptyKey(branch);
            store.RemoveEmptyTestNamespace();
            File.WriteAllText(Path.Combine(root, "native-registry-" + id + ".txt"), "PASS native private-HKCU tests; Office/COM registration namespaces untouched.");
            Console.WriteLine("PASS native private-HKCU tests, exact raw types, backup/restore and empty-key cleanup.");
            return 0;
        }
        catch (Exception ex) { Console.Error.WriteLine(ex + "\nPrivater Testschlüssel zur Diagnose erhalten: " + id); return 1; }
    }
}
