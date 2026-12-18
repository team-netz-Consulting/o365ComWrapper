using System.Runtime.InteropServices;

namespace O365ComWrapper.Com;

public sealed partial class DiagnosticServer
{
    private int InvokeRefresh(nint self, nint application, ushort flags, ref Parameters args,
        nint result, nint argError, bool closed, uint lcid)
    {
        var hr = MemberNotFound; bool? background = null;
        if (flags is 1 or 3)
        {
            if (args.Count > 1) hr = unchecked((int)0x8002000E);
            else if (args.NamedCount > 0 && Marshal.ReadInt32(args.NamedIds) != 0) hr = unchecked((int)0x80020004);
            else if (args.Count == 0) hr = 0;
            else
            {
                var type = Marshal.ReadInt16(args.Arguments);
                if (type == 0 || type == 10 && Marshal.ReadInt32(args.Arguments, 8) == unchecked((int)0x80020004)) hr = 0;
                else if (type == 11 && Marshal.ReadInt16(args.Arguments, 8) is 0 or -1)
                { hr = 0; background = Marshal.ReadInt16(args.Arguments, 8) != 0; }
                else { hr = unchecked((int)0x80020005); if (argError != 0) Marshal.WriteInt32(argError, 0); }
            }
        }
        if (closed) hr = unchecked((int)0x800401FD);
        if (hr == 0 && exporter is null) hr = unchecked((int)0x80004001); // E_NOTIMPL: diagnostics never claim an import.
        log.Write("COM.QueryTable.Refresh.Request", new { objectId = self.ToInt64(), flags, lcid, argumentCount = args.Count,
            backgroundQuery = background, diagnosticOnly = exporter is null, hresult = hr });
        if (hr != 0) return hr;
        var root = instances[application];
        if (root.ProgressFinished)
        {
            root.Progress?.Dispose();
            root.Progress = new ExportProgressWindow(log);
            root.ProgressFinished = false;
        }
        root.Progress?.Report(new("EMS-Export wird vorbereitet …"));
        try
        {
            var query = instances[self];
            object Option(string name) { var option = TextOptionsById[TextOptionId(name)]; return query.TextOptions.GetValueOrDefault(option.Id, option.Initial); }
            if (query.Sql is not null || query.RowNumbers || query.FillAdjacentFormulas ||
                (int)Option("TextFileStartRow") != 1 || (int)Option("TextFileTextQualifier") != 1 ||
                new[] { "TextFileConsecutiveDelimiter", "TextFileTabDelimiter", "TextFileSemicolonDelimiter", "TextFileCommaDelimiter", "TextFileSpaceDelimiter" }.Any(n => (bool)Option(n)))
                throw new NotSupportedException("Refresh unterstützt das gemessene EMS-Pipe-Format ohne SQL, Zusatzspalten oder weitere Trennzeichen.");
            if (query.TextOptions.TryGetValue(TextOptionId("TextFilePlatform"), out var platform) && (int)platform != 1200)
                throw new NotSupportedException("Refresh erwartet UTF-16-LE mit BOM; abweichende TextFilePlatform ist nicht freigegeben.");
            foreach (var (name, expected) in new[] { ("TextFileDecimalSeparator", ","), ("TextFileThousandsSeparator", ".") })
                if (query.TextOptions.TryGetValue(TextOptionId(name), out var separator) && (string)separator != expected)
                    throw new NotSupportedException("Refresh erwartet de-DE-Trennzeichen.");
            var types = query.TextOptions.TryGetValue(TextOptionId("TextFileColumnDataTypes"), out var array)
                ? ((object[])array).Select(Convert.ToInt32).ToArray() : [];
            var refresh = new TextRefreshRequest(query.Connection ?? "", instances[query.Destination].Range!.ToString(),
                query.TextFileParseType, (string)Option("TextFileOtherDelimiter"), types, query.FieldNames, query.AdjustColumnWidth);
            var converted = exporter!.Export(refresh, root.Progress);
            var sheet = instances[query.Parent].Parent;
            var workbook = instances[instances[sheet].Parent];
            workbook.ExportPath = converted.OutputPath; workbook.ExportOpened = false;
            if (!exporter.OpenAfterConversion)
            {
                root.Progress?.Dispose(); root.ProgressFinished = true;
            }
            else root.Progress?.Report(new("Excel-Datei erstellt. Auf Freigabe durch EMS warten …"));
            OpenCompletedWorkbooks(application);
            if (result != 0) { Marshal.WriteInt16(result, 11); Marshal.WriteInt16(result, 8, -1); }
            return 0;
        }
        catch (Exception ex)
        {
            root.Progress?.Fail(ex.Message);
            hr = ex is NotSupportedException ? unchecked((int)0x80004001) : unchecked((int)0x800A03EC);
            log.Write("COM.QueryTable.Refresh.Failed", new { objectId = self.ToInt64(), ex.Message, hresult = hr });
            return hr;
        }
    }
    private void OpenCompletedWorkbooks(nint application)
    {
        if (exporter is null || !exporter.OpenAfterConversion || !instances[application].Visible) return;
        var opened = false;
        foreach (var workbook in instances.Values.Where(x => x.Workbook && x.Application == application && x.ExportPath is not null && !x.ExportOpened))
        {
            instances[application].Progress?.Report(new("Datei an LibreOffice übergeben …"));
            exporter.Open(workbook.ExportPath!); workbook.ExportOpened = true;
            opened = true;
        }
        if (opened)
        {
            instances[application].Progress?.Dispose();
            instances[application].ProgressFinished = true;
        }
    }
}
