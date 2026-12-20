using O365ComWrapper.Conversion;

namespace O365ComWrapper.Com;

public sealed record TextRefreshRequest(string Connection, string Destination, int ParseType,
    string Delimiter, int[] ColumnTypes, bool Header, bool AdjustColumnWidth);

public sealed class TextRefreshExporter(Settings settings, Log log)
{
    public ConversionResult Export(TextRefreshRequest request, IProgress<ConversionProgress>? progress = null)
    {
        log.Write("COM.Refresh.Input", new { sourcePath = request.Connection.StartsWith("TEXT;", StringComparison.OrdinalIgnoreCase) ? request.Connection[5..] : null,
            allowedInputDirectories = settings.Conversion.ResolveAllowedInputDirectories(), tempDirectory = Environment.GetEnvironmentVariable("TEMP") });
        if (!request.Connection.StartsWith("TEXT;", StringComparison.OrdinalIgnoreCase) || request.Connection.Length <= 5)
            throw new NotSupportedException("Refresh unterstützt ausschließlich lokale TEXT-Verbindungen.");
        if (request.Destination != "A1" || request.ParseType != 1 || request.Delimiter != "|")
            throw new NotSupportedException("EMS-Import unterstützt A1, xlDelimited und das Pipe-Trennzeichen.");
        if (request.ColumnTypes.Any(x => x is not (1 or 2)))
            throw new NotSupportedException("EMS-Spaltentypen: General (1) oder Text (2).");
        // Clone the conversion configuration: COM options must not alter other clients or CLI settings.
        var config = System.Text.Json.JsonSerializer.Deserialize<ConversionSettings>(
            System.Text.Json.JsonSerializer.Serialize(settings.Conversion))!;
        config.Header = request.Header; config.AutoFitColumns = request.AdjustColumnWidth;
        if (request.ColumnTypes.Length != 0)
        {
            config.AllColumnsAsText = false;
            config.ColumnTypes = request.ColumnTypes.Select((type, i) => (type, i))
                .ToDictionary(x => (x.i + 1).ToString(System.Globalization.CultureInfo.InvariantCulture), x => x.type == 2 ? "Text" : "General");
        }
        var result = Converter.Convert(request.Connection[5..], config, progress, log);
        log.Write("COM.Refresh.Complete", new { result.OutputPath, result.Rows, result.Columns, imported = true });
        return result;
    }
    public void Open(string path) => LibreOfficeLauncher.Open(path, settings.LibreOffice, log: log);
    public bool OpenAfterConversion => settings.LibreOffice.OpenAfterConversion;
}
