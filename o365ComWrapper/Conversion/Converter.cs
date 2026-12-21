using System.Diagnostics;
using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml;

namespace O365ComWrapper.Conversion;

public sealed record ConversionResult(string OutputPath, int Rows, int Columns);

public static class Converter
{
    public static ConversionResult Convert(string input, ConversionSettings settings, IProgress<ConversionProgress>? progress = null, Log? log = null)
    {
        progress?.Report(new("Auf Exportdatei warten …"));
        var roots = settings.ResolveAllowedInputDirectories();
        var path = Path.GetFullPath(input);
        if (path.StartsWith(@"\\", StringComparison.Ordinal) || path.IndexOf(':', 2) >= 0 ||
            !string.Equals(Path.GetExtension(path), ".html", StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException($"Erwartet wird eine lokale .html-Datei ohne UNC-/Gerätepfad oder alternativen Datenstrom. Eingabe: {path}");
        if (!roots.Any(root => path.StartsWith(root.TrimEnd('\\') + "\\", StringComparison.OrdinalIgnoreCase)))
            throw new InvalidDataException($"Eingabedatei liegt außerhalb AllowedInputDirectory. Eingabe: {path}; erlaubt: {string.Join("; ", roots)}");
        if (new DriveInfo(Path.GetPathRoot(path)!).DriveType is not (DriveType.Fixed or DriveType.Removable or DriveType.Ram))
            throw new InvalidDataException("Die Eingabe muss auf einem lokalen Laufwerk liegen.");
        using var source = OpenReady(path, settings);
        RejectLinks(path);
        try
        {
            if (source.Length > settings.MaxInputBytes) throw new InvalidDataException("Quelldatei überschreitet MaxInputBytes.");
            return ConvertOpened(path, source, settings, progress);
        }
        catch (Exception ex)
        {
            log?.SaveFailedInput(source, path, ex.Message);
            throw;
        }
    }
    private static ConversionResult ConvertOpened(string path, FileStream source, ConversionSettings settings, IProgress<ConversionProgress>? progress)
    {
        var count = 0;
        var columns = -1;
        var dropLast = true;
        var lastPercent = -1;
        void ReadingProgress()
        {
            var percent = (int)(source.Position * 30 / Math.Max(1, source.Length));
            if (percent == lastPercent) return;
            lastPercent = percent;
            progress?.Report(new("Daten einlesen und prüfen …", percent));
        }
        progress?.Report(new("Daten einlesen und prüfen …", 0));
        foreach (var row in Rows(source))
        {
            if (columns < 0) columns = row.Cells.Length;
            if (row.Cells.Length != columns) throw new InvalidDataException($"Zeile {row.Line}: {row.Cells.Length} statt {columns} Felder.");
            dropLast &= row.TrailingDelimiter && row.Cells[^1] == "";
            foreach (var cell in row.Cells)
            {
                if (cell.Length > 32767) throw new InvalidDataException($"Zeile {row.Line}: Zelltext länger als 32767 Zeichen.");
                XmlConvert.VerifyXmlChars(cell);
            }
            if (++count > 1048576) throw new InvalidDataException("Mehr als 1048576 Zeilen.");
            ReadingProgress();
        }
        if (count == 0) throw new InvalidDataException("Exportdatei enthält keine Zeilen.");
        if (dropLast) columns--;
        if (columns is < 1 or > 16384) throw new InvalidDataException("Ungültige Spaltenanzahl.");
        if (settings.ColumnTypes.Keys.Any(key => int.Parse(key, CultureInfo.InvariantCulture) > columns))
            throw new InvalidDataException("ColumnTypes verweist auf eine nicht vorhandene Spalte.");
        var directory = Settings.Resolve(settings.OutputDirectory);
        Directory.CreateDirectory(directory);
        RejectLinks(directory);
        var output = Path.Combine(directory, $"{Path.GetFileNameWithoutExtension(path)}_{DateTime.Now:yyyyMMdd_HHmmss}_{Guid.NewGuid():N}.xlsx");
        var temp = output + ".tmp";
        try
        {
            using (var file = new FileStream(temp, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None))
            {
                using (var zip = new ZipArchive(file, ZipArchiveMode.Create, true)) WriteWorkbook(zip, source, settings, columns, count, progress);
                progress?.Report(new("Excel-Datei fertigstellen …", 99));
                file.Flush(true);
            }
            File.Move(temp, output, false);
            progress?.Report(new("Excel-Datei erstellt.", 100));
            return new(output, count, columns);
        }
        finally { if (File.Exists(temp)) File.Delete(temp); }
    }
    private static FileStream OpenReady(string path, ConversionSettings settings)
    {
        var timer = Stopwatch.StartNew();
        while (true)
        {
            try
            {
                // Exclusive access prevents writers changing the source between validation and writing.
                return new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.None);
            }
            catch (IOException) when (timer.Elapsed.TotalSeconds < settings.ReadinessTimeoutSeconds) { Thread.Sleep(150); }
        }
    }
    private static IEnumerable<DataRow> Rows(Stream stream)
    {
        stream.Position = 0;
        if (stream.ReadByte() != 0xff || stream.ReadByte() != 0xfe) throw new InvalidDataException("UTF-16-LE-BOM fehlt.");
        if (stream.Length % 2 != 0) throw new InvalidDataException("Unvollständige UTF-16-Codeeinheit.");
        using var reader = new StreamReader(stream, new UnicodeEncoding(false, false, true), false, 4096, true);
        foreach (var row in DelimitedParser.Read(reader, allowUnescapedQuotes: true)) yield return row;
    }
    public static void RejectLinks(string path)
    {
        for (var p = path; p is not null; p = Path.GetDirectoryName(p))
            if ((File.GetAttributes(p) & FileAttributes.ReparsePoint) != 0) throw new InvalidDataException("Reparse-/Linkpfade werden nicht unterstützt.");
    }
    private const string Ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static void WriteWorkbook(ZipArchive zip, Stream source, ConversionSettings settings, int columns, int rows, IProgress<ConversionProgress>? progress)
    {
        Add(zip, "[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/><Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/><Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/></Types>");
        Add(zip, "_rels/.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
        Add(zip, "xl/workbook.xml", $"<workbook xmlns=\"{Ns}\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets><sheet name=\"EMS Export\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>");
        Add(zip, "xl/_rels/workbook.xml.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/><Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/></Relationships>");
        Add(zip, "xl/styles.xml", $"<styleSheet xmlns=\"{Ns}\"><fonts count=\"2\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font><font><b/><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts><fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills><borders count=\"1\"><border/></borders><cellStyleXfs count=\"1\"><xf/></cellStyleXfs><cellXfs count=\"4\"><xf numFmtId=\"49\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/><xf numFmtId=\"49\" fontId=\"1\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/><xf numFmtId=\"14\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/></cellXfs><cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>");
        var widths = new int[columns];
        var scanned = 0;
        var lastPercent = -1;
        void Report(string message, int percent)
        {
            if (percent == lastPercent) return;
            lastPercent = percent;
            progress?.Report(new(message, percent));
        }
        Report("Spaltenbreiten ermitteln …", 30);
        foreach (var row in Rows(source))
        {
            for (var i = 0; i < columns; i++) widths[i] = Math.Max(widths[i], Math.Min(settings.MaxColumnWidth, row.Cells[i].Length + 2));
            Report("Spaltenbreiten ermitteln …", 30 + (int)(++scanned * 15L / rows));
        }
        using var entry = zip.CreateEntry("xl/worksheets/sheet1.xml").Open();
        using var xml = XmlWriter.Create(entry, new XmlWriterSettings { Encoding = new UTF8Encoding(false), CloseOutput = false, NewLineHandling = NewLineHandling.Entitize });
        xml.WriteStartDocument(); xml.WriteStartElement("worksheet", Ns);
        xml.WriteStartElement("sheetViews"); xml.WriteStartElement("sheetView"); xml.WriteAttributeString("workbookViewId", "0");
        if (settings.Header && settings.FreezeFirstRow)
        {
            xml.WriteStartElement("pane"); xml.WriteAttributeString("ySplit", "1"); xml.WriteAttributeString("topLeftCell", "A2"); xml.WriteAttributeString("activePane", "bottomLeft"); xml.WriteAttributeString("state", "frozen"); xml.WriteEndElement();
        }
        xml.WriteEndElement(); xml.WriteEndElement();
        xml.WriteStartElement("cols");
        for (var i = 0; i < columns; i++)
        {
            xml.WriteStartElement("col"); xml.WriteAttributeString("min", (i + 1).ToString()); xml.WriteAttributeString("max", (i + 1).ToString());
            xml.WriteAttributeString("width", (settings.AutoFitColumns ? Math.Max(5, widths[i]) : 10).ToString()); xml.WriteAttributeString("customWidth", "1"); xml.WriteEndElement();
        }
        xml.WriteEndElement(); xml.WriteStartElement("sheetData");
        var r = 0;
        Report("Excel-Datei erstellen …", 45);
        foreach (var row in Rows(source))
        {
            r++; xml.WriteStartElement("row"); xml.WriteAttributeString("r", r.ToString());
            for (var i = 0; i < columns; i++)
            {
                var text = row.Cells[i];
                var type = settings.AllColumnsAsText || (settings.Header && r == 1) ? "Text" : settings.ColumnTypes.GetValueOrDefault((i + 1).ToString(), "Text");
                if (type == "General")
                {
                    var culture = CultureInfo.GetCultureInfo(settings.Culture);
                    type = DateTime.TryParseExact(text, ["dd.MM.yyyy", "d.M.yyyy"], culture, DateTimeStyles.None, out var parsedDate)
                        ? parsedDate >= new DateTime(1900, 3, 1) ? "Date" : "Text"
                        : decimal.TryParse(text, NumberStyles.Number, culture, out _) ? "Decimal" : "Text";
                }
                xml.WriteStartElement("c"); xml.WriteAttributeString("r", ColumnName(i + 1) + r);
                if (type == "Text" || text == "")
                {
                    xml.WriteAttributeString("t", "inlineStr"); xml.WriteAttributeString("s", settings.Header && r == 1 ? "1" : "0");
                    xml.WriteStartElement("is"); xml.WriteStartElement("t"); xml.WriteAttributeString("xml", "space", "http://www.w3.org/XML/1998/namespace", "preserve");
                    xml.WriteString(EscapeSpreadsheetText(text)); xml.WriteEndElement(); xml.WriteEndElement();
                }
                else
                {
                    var culture = CultureInfo.GetCultureInfo(settings.Culture);
                    string value;
                    if (type == "Decimal" && decimal.TryParse(text, NumberStyles.Number, culture, out var number)) value = number.ToString(CultureInfo.InvariantCulture);
                    else if (type == "Date" && DateTime.TryParseExact(text, ["dd.MM.yyyy", "d.M.yyyy"], culture, DateTimeStyles.None, out var date) && date >= new DateTime(1900, 3, 1)) value = date.ToOADate().ToString(CultureInfo.InvariantCulture);
                    else throw new InvalidDataException($"Zeile {row.Line}, Spalte {i + 1}: ungültiger Wert für {type}.");
                    xml.WriteAttributeString("s", type == "Date" ? "3" : "2"); xml.WriteElementString("v", value);
                }
                xml.WriteEndElement();
            }
            xml.WriteEndElement();
            Report("Excel-Datei erstellen …", 45 + (int)(r * 53L / rows));
        }
        xml.WriteEndElement();
        if (settings.Header && settings.AutoFilter) { xml.WriteStartElement("autoFilter"); xml.WriteAttributeString("ref", $"A1:{ColumnName(columns)}{rows}"); xml.WriteEndElement(); }
        xml.WriteEndElement(); xml.WriteEndDocument();
    }
    // Prevent literal _xNNNN_ values being interpreted as SpreadsheetML escapes.
    private static string EscapeSpreadsheetText(string text) => System.Text.RegularExpressions.Regex.Replace(text, "_x[0-9A-Fa-f]{4}_", m => "_x005F_" + m.Value[1..]);
    private static void Add(ZipArchive zip, string name, string content) { using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false)); writer.Write(content); }
    public static string ColumnName(int column) { var s = ""; while (column > 0) { column--; s = (char)('A' + column % 26) + s; column /= 26; } return s; }
}
