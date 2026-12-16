using System.Runtime.InteropServices;

namespace O365ComWrapper.Com;

public sealed partial class DiagnosticServer
{
    // Explicitly authorized prospective diagnostic options. These never import data or run Refresh.
    // DISPIDs are private to this late-bound server; no Excel type library is advertised.
    private sealed record TextOption(int Id, string Name, object Initial, object Sample,
        int Min = 0, int Max = 0, int[]? Enum = null);
    private static readonly TextOption[] TextOptions =
    [
        new(0x7001, "TextFilePromptOnRefresh", false, true),
        new(0x7002, "TextFilePlatform", 1252, 65001, 1, 65535),
        new(0x7003, "TextFileStartRow", 1, 2, 1, 32767),
        new(0x7004, "TextFileTextQualifier", 1, -4142, Enum: [1, 2, -4142]),
        new(0x7005, "TextFileConsecutiveDelimiter", false, true),
        new(0x7006, "TextFileTabDelimiter", false, true),
        new(0x7007, "TextFileSemicolonDelimiter", false, true),
        new(0x7008, "TextFileCommaDelimiter", false, true),
        new(0x7009, "TextFileSpaceDelimiter", false, true),
        new(0x700A, "TextFileOtherDelimiter", "", "|"),
        new(0x700B, "TextFileColumnDataTypes", new object[] { 1 }, new object[] { 2, 1, 4, 9 }, 1, 10),
        new(0x700C, "TextFileFixedColumnWidths", new object[] { 1 }, new object[] { 5, 4 }, 1, 32767),
        new(0x700D, "TextFileDecimalSeparator", ".", ","),
        new(0x700E, "TextFileThousandsSeparator", ",", "."),
        new(0x700F, "TextFileTrailingMinusNumbers", true, false),
        new(0x7010, "BackgroundQuery", true, false),
        new(0x7011, "RefreshWithRefreshAll", true, false),
        new(0x7012, "TextFileVisualLayout", 1, 2, Enum: [1, 2])
    ];
    private static readonly Dictionary<int, TextOption> TextOptionsById = TextOptions.ToDictionary(x => x.Id);
    private static int TextOptionId(string? name) => TextOptions.FirstOrDefault(x =>
        string.Equals(x.Name, name, StringComparison.OrdinalIgnoreCase))?.Id ?? -1;

    private static int ReadTextOption(TextOption option, nint variant, out object? value)
    {
        value = null;
        const int mismatch = unchecked((int)0x80020005), invalid = unchecked((int)0x80070057);
        var type = (ushort)Marshal.ReadInt16(variant);
        if (option.Initial is bool)
        {
            if (type != 11 || Marshal.ReadInt16(variant, 8) is not (0 or -1)) return mismatch;
            value = Marshal.ReadInt16(variant, 8) != 0;
        }
        else if (option.Initial is int)
        {
            if (type is not (2 or 3)) return mismatch;
            var number = type == 2 ? Marshal.ReadInt16(variant, 8) : Marshal.ReadInt32(variant, 8);
            if (option.Enum is not null ? !option.Enum.Contains(number) : number < option.Min || number > option.Max) return invalid;
            value = number;
        }
        else if (option.Initial is string)
        {
            if (type != 8) return mismatch;
            var pointer = Marshal.ReadIntPtr(variant, 8);
            var text = pointer == 0 ? "" : Marshal.PtrToStringBSTR(pointer);
            if (text.Contains('\0')) return invalid;
            // Excel uses only the first character of OtherDelimiter; keep input bounded.
            if (option.Name == "TextFileOtherDelimiter")
            {
                if (text.Length > 32768) return invalid;
                if (text.Length > 1) text = text[..1];
            }
            else if (text.Length > 1) return invalid;
            value = text;
        }
        else
        {
            if (type is not (0x2002 or 0x2003 or 0x200C)) return mismatch;
            if (Marshal.GetObjectForNativeVariant(variant) is not Array array || array.Rank != 1 || array.Length is < 1 or > 16384) return invalid;
            var copy = new object[array.Length]; var i = 0;
            foreach (var element in array)
            {
                if (element is not (short or int)) return mismatch;
                var number = Convert.ToInt32(element);
                if (number < option.Min || number > option.Max) return invalid;
                copy[i++] = number;
            }
            value = copy;
        }
        return 0;
    }

    private int InvokeTextOption(nint self, TextOption option, ushort flags, ref Parameters args,
        nint result, nint argError, bool closed, uint lcid)
    {
        var hr = MemberNotFound; object? requested = null;
        if (flags is 2 or 3) hr = args.Count == 0 ? 0 : unchecked((int)0x8002000E);
        else if (flags == 4)
        {
            if (args.Count != 1) hr = unchecked((int)0x8002000E);
            else if (args.NamedCount != 1 || Marshal.ReadInt32(args.NamedIds) != -3) hr = unchecked((int)0x80020004);
            else
            {
                hr = ReadTextOption(option, args.Arguments, out requested);
                if (hr == unchecked((int)0x80020005) && argError != 0) Marshal.WriteInt32(argError, 0);
            }
        }
        if (closed) hr = unchecked((int)0x800401FD);
        log.Write("COM.Invoke", new { objectId = self.ToInt64(), objectKind = "QueryTable", dispid = option.Id,
            flags, lcid, types = args.Count == 0 ? Array.Empty<ushort>() : new[] { (ushort)Marshal.ReadInt16(args.Arguments) },
            named = args.NamedCount == 0 ? Array.Empty<int>() : new[] { Marshal.ReadInt32(args.NamedIds) }, hresult = hr });
        if (hr != 0) return hr;
        if (flags == 4)
        {
            instances[self].TextOptions[option.Id] = requested!;
            log.Write("COM.QueryTable." + option.Name, new { objectId = self.ToInt64(), requested, diagnosticOnly = true, imported = false });
        }
        else if (result != 0)
            Marshal.GetNativeVariantForObject(instances[self].TextOptions.GetValueOrDefault(option.Id, option.Initial), result);
        return 0;
    }

    private static void ProbeTextImportOptions(nint queryTable, nint application)
    {
        var size = IntPtr.Size == 8 ? 24 : 16;
        var input = Marshal.AllocHGlobal(size); var output = Marshal.AllocHGlobal(size);
        var ids = Marshal.AllocHGlobal(8); var nameArray = Marshal.AllocHGlobal(IntPtr.Size);
        for (var i = 0; i < size; i++) { Marshal.WriteByte(input, i, 0); Marshal.WriteByte(output, i, 0); }
        var empty = Guid.Empty;
        int Call(nint target, int id, ushort flags, ref Parameters args, nint result = 0) =>
            Marshal.GetDelegateForFunctionPointer<InvokeCall>(Marshal.ReadIntPtr(Marshal.ReadIntPtr(target), 6 * IntPtr.Size))
                (target, id, ref empty, 2048, flags, ref args, result, 0, ids + 4);
        static bool Equal(object? a, object b) => a is Array first && b is Array second
            ? first.Cast<object>().SequenceEqual(second.Cast<object>()) : Equals(a, b);
        try
        {
            var none = new Parameters();
            var write = new Parameters { Arguments = input, Count = 1, NamedIds = ids, NamedCount = 1 };
            foreach (var option in TextOptions)
            {
                var text = Marshal.StringToHGlobalUni(option.Name.ToLowerInvariant());
                try
                {
                    Marshal.WriteIntPtr(nameArray, text);
                    var names = Marshal.GetDelegateForFunctionPointer<Names>(Marshal.ReadIntPtr(Marshal.ReadIntPtr(queryTable), 5 * IntPtr.Size));
                    Marshal.ThrowExceptionForHR(names(queryTable, ref empty, nameArray, 1, 2048, ids));
                    if (Marshal.ReadInt32(ids) != option.Id) throw new IOException(option.Name + " name resolution failed");
                }
                finally { Marshal.FreeHGlobal(text); }
                void Read(object expected)
                {
                    foreach (ushort flag in new ushort[] { 2, 3 })
                    {
                        Marshal.ThrowExceptionForHR(Call(queryTable, option.Id, flag, ref none, output));
                        if (!Equal(Marshal.GetObjectForNativeVariant(output), expected)) throw new IOException(option.Name + " roundtrip failed");
                        Marshal.ThrowExceptionForHR(VariantClear(output));
                    }
                }
                Read(option.Initial);
                Marshal.WriteInt32(ids, -3);
                foreach (var value in new[] { option.Sample, option.Initial })
                {
                    VariantClear(input); Marshal.GetNativeVariantForObject(value, input);
                    Marshal.ThrowExceptionForHR(Call(queryTable, option.Id, 4, ref write)); Read(value);
                }
                VariantClear(input); Marshal.GetNativeVariantForObject(option.Initial is bool ? 42 : false, input);
                if (Call(queryTable, option.Id, 4, ref write) != unchecked((int)0x80020005) || Marshal.ReadInt32(ids, 4) != 0)
                    throw new IOException(option.Name + " type error not reported");
                Read(option.Initial);
                if (Call(queryTable, option.Id, 2, ref write) != unchecked((int)0x8002000E) ||
                    Call(queryTable, option.Id, 1, ref none) != MemberNotFound ||
                    Call(queryTable, option.Id, 8, ref write) != MemberNotFound ||
                    Call(application, option.Id, 2, ref none) != MemberNotFound)
                    throw new IOException(option.Name + " member/argument boundaries failed");
                object invalid = option.Initial switch { int => int.MinValue, string => "\0", Array => new object[] { 0 }, _ => (object)42 };
                VariantClear(input); Marshal.GetNativeVariantForObject(invalid, input);
                var expectedError = option.Initial is bool ? unchecked((int)0x80020005) : unchecked((int)0x80070057);
                if (Call(queryTable, option.Id, 4, ref write) != expectedError) throw new IOException(option.Name + " value limits failed");
                Read(option.Initial);
                if (option.Initial is Array)
                {
                    foreach (var array in new object[] { new short[] { 1, 2 }, new int[] { 1, 2 } })
                    {
                        VariantClear(input); Marshal.GetNativeVariantForObject(array, input);
                        Marshal.ThrowExceptionForHR(Call(queryTable, option.Id, 4, ref write)); Read(new object[] { 1, 2 });
                    }
                    foreach (var array in new object[] { Array.Empty<object>(), new object[,] { { 1, 2 } }, new object[] { "1" } })
                    {
                        VariantClear(input); Marshal.GetNativeVariantForObject(array, input);
                        if (Call(queryTable, option.Id, 4, ref write) >= 0) throw new IOException(option.Name + " invalid array accepted");
                        Read(new object[] { 1, 2 });
                    }
                    VariantClear(input); Marshal.GetNativeVariantForObject(option.Initial, input);
                    Marshal.ThrowExceptionForHR(Call(queryTable, option.Id, 4, ref write));
                }
                if (option.Name == "TextFileOtherDelimiter")
                {
                    VariantClear(input); Marshal.GetNativeVariantForObject("|ignored", input);
                    Marshal.ThrowExceptionForHR(Call(queryTable, option.Id, 4, ref write)); Read("|");
                    VariantClear(input); Marshal.GetNativeVariantForObject(option.Initial, input);
                    Marshal.ThrowExceptionForHR(Call(queryTable, option.Id, 4, ref write));
                }
            }
            Console.WriteLine("QueryTable.TextImportOptions: 18 prospective options, Boolean/integer/BSTR/SAFEARRAY roundtrips and errors verified; no import.");
        }
        finally
        {
            VariantClear(input); VariantClear(output); Marshal.FreeHGlobal(input); Marshal.FreeHGlobal(output);
            Marshal.FreeHGlobal(ids); Marshal.FreeHGlobal(nameArray);
        }
    }
}
