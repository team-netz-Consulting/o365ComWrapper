using System.Runtime.InteropServices;
using O365ComWrapper.Registry;

namespace O365ComWrapper.Com;

public sealed partial class DiagnosticServer
{
    // Own transient diagnostic CLSID, but an enabled exporter in the test host. No registry writes.
    public static void ProbeTextRefresh(string inputPath)
    {
        var empty = Guid.Empty; var iid = DispatchId; var clsid = new Guid(RegistrationService.DiagnosticClsid);
        Marshal.ThrowExceptionForHR(CoInitializeEx(0, 2));
        var size = IntPtr.Size == 8 ? 24 : 16;
        var values = Marshal.AllocHGlobal(size * 2); var result = Marshal.AllocHGlobal(size);
        var ids = Marshal.AllocHGlobal(8); var namesBuffer = Marshal.AllocHGlobal(IntPtr.Size * 2);
        for (var i = 0; i < size * 2; i++) Marshal.WriteByte(values, i, 0);
        for (var i = 0; i < size; i++) Marshal.WriteByte(result, i, 0);
        var objects = new List<nint>();
        int Resolve(nint target, string name, string? parameter = null)
        {
            var text = Marshal.StringToHGlobalUni(name); var param = parameter is null ? 0 : Marshal.StringToHGlobalUni(parameter);
            try
            {
                Marshal.WriteIntPtr(namesBuffer, text); Marshal.WriteIntPtr(namesBuffer, IntPtr.Size, param);
                var call = Marshal.GetDelegateForFunctionPointer<Names>(Marshal.ReadIntPtr(Marshal.ReadIntPtr(target), 5 * IntPtr.Size));
                Marshal.ThrowExceptionForHR(call(target, ref empty, namesBuffer, parameter is null ? 1u : 2u, 2048, ids));
                if (parameter is not null && Marshal.ReadInt32(ids, 4) != 0) throw new IOException("Refresh.BackgroundQuery name binding failed");
                return Marshal.ReadInt32(ids);
            }
            finally { Marshal.FreeHGlobal(text); if (param != 0) Marshal.FreeHGlobal(param); }
        }
        int Call(nint target, string name, ushort flags, ref Parameters args)
        {
            var id = Resolve(target, name);
            if (flags == 4) Marshal.WriteInt32(ids, -3);
            return Marshal.GetDelegateForFunctionPointer<InvokeCall>(Marshal.ReadIntPtr(Marshal.ReadIntPtr(target), 6 * IntPtr.Size))
                (target, id, ref empty, 2048, flags, ref args, result, 0, ids + 4);
        }
        nint ObjectResult()
        {
            if (Marshal.ReadInt16(result) != 9) throw new IOException("Expected VT_DISPATCH");
            var value = Marshal.ReadIntPtr(result, 8); Marshal.WriteInt16(result, 0); objects.Add(value); return value;
        }
        void Set(nint target, string name, object value)
        {
            VariantClear(values); Marshal.GetNativeVariantForObject(value, values);
            var args = new Parameters { Arguments = values, Count = 1, NamedIds = ids, NamedCount = 1 };
            Marshal.ThrowExceptionForHR(Call(target, name, 4, ref args)); VariantClear(result);
        }
        try
        {
            Marshal.ThrowExceptionForHR(CoCreateInstance(ref clsid, 0, 4, ref iid, out var app)); objects.Add(app);
            var none = new Parameters();
            Marshal.ThrowExceptionForHR(Call(app, "Workbooks", 2, ref none)); var books = ObjectResult();
            Marshal.ThrowExceptionForHR(Call(books, "Add", 1, ref none)); ObjectResult();
            Marshal.ThrowExceptionForHR(Call(app, "ActiveSheet", 2, ref none)); var sheet = ObjectResult();
            Set(app, "Visible", false);
            VariantClear(values); Marshal.GetNativeVariantForObject("A1", values);
            var one = new Parameters { Arguments = values, Count = 1 };
            Marshal.ThrowExceptionForHR(Call(app, "Range", 2, ref one)); var range = ObjectResult();
            Marshal.ThrowExceptionForHR(Call(sheet, "QueryTables", 2, ref none)); var tables = ObjectResult();
            VariantClear(values); Marshal.AddRef(range); Marshal.WriteInt16(values, 9); Marshal.WriteIntPtr(values, 8, range);
            Marshal.GetNativeVariantForObject("TEXT;" + inputPath, values + size);
            var add = new Parameters { Arguments = values, Count = 2 };
            Marshal.ThrowExceptionForHR(Call(tables, "Add", 1, ref add)); var query = ObjectResult();
            VariantClear(values); VariantClear(values + size);
            Set(query, "TextFileParseType", 1); Set(query, "TextFileOtherDelimiter", "|");
            Set(query, "TextFileColumnDataTypes", new[] { 2,1,2,2,2,2,2,2,2,2,2,2,2,1,1,1,1,2,2,2,2,2,2,2,1,2,1,1,2,1,2,2,1,1,1,1,2,1,2 });
            Resolve(query, "Refresh", "BackgroundQuery");
            VariantClear(values); Marshal.GetNativeVariantForObject(false, values); Marshal.WriteInt32(ids, 0);
            var refresh = new Parameters { Arguments = values, Count = 1, NamedIds = ids, NamedCount = 1 };
            // Call resolves the method again, so retain the parameter name in a separate slot.
            refresh.NamedIds = ids + 4; Marshal.WriteInt32(ids, 4, 0);
            Marshal.ThrowExceptionForHR(Call(query, "Refresh", 1, ref refresh));
            if (Marshal.ReadInt16(result) != 11 || Marshal.ReadInt16(result, 8) != -1) throw new IOException("Refresh must return VT_BOOL True only after conversion");
            VariantClear(result);
            Set(app, "Visible", true); Set(app, "Visible", true); // Open the finished workbook exactly once.
            Set(query, "TextFileParseType", 2);
            if (Call(query, "Refresh", 1, ref none) != unchecked((int)0x80004001)) throw new IOException("Unsupported format claimed successful refresh");
            VariantClear(result);
            Marshal.ThrowExceptionForHR(Call(app, "Quit", 1, ref none));
            Console.WriteLine("PASS native Refresh created XLSX, deferred Calc until Visible, preserved failed-refresh semantics.");
        }
        finally
        {
            VariantClear(values); VariantClear(values + size); VariantClear(result);
            foreach (var obj in objects.AsEnumerable().Reverse()) Marshal.Release(obj);
            Marshal.FreeHGlobal(values); Marshal.FreeHGlobal(result); Marshal.FreeHGlobal(ids); Marshal.FreeHGlobal(namesBuffer); CoUninitialize();
        }
    }
}
