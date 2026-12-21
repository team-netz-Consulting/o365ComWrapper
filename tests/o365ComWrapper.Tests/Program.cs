using System.Diagnostics;
using System.IO.Compression;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using O365ComWrapper;
using O365ComWrapper.Com;
using O365ComWrapper.Conversion;
using O365ComWrapper.Registry;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using System.Security.AccessControl;
using System.Security.Principal;
using System.ComponentModel;

internal static class Entry
{
[STAThread]
public static int Main(string[] args)
{
var root = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "../../../../../../artifacts/tests"));
Directory.CreateDirectory(root);
var comLogDirectory = Environment.GetEnvironmentVariable("O365COMWRAPPER_TEST_LOG_DIRECTORY") ?? Path.Combine(root, "logs");
if (args.FirstOrDefault() == "--registry-integration") return IsolatedRegistryTests.Run(root);
if (args.FirstOrDefault() == "--close-progress-error")
{
    var processId = int.Parse(args[1], System.Globalization.CultureInfo.InvariantCulture);
    nint window = 0;
    if (!SpinWait.SpinUntil(() =>
    {
        window = ComHostTestControl.ProgressWindow(processId);
        return window != 0 && ComHostTestControl.Text(ComHostTestControl.FindWindowEx(window, 0, "STATIC", null)).Contains("nicht abgeschlossen");
    }, 5000)) { Console.Error.WriteLine("Expected persistent export error window"); return 1; }
    ComHostTestControl.Close(window); return 0;
}
if (args.FirstOrDefault() == "--com-server-export")
{
    var input = Environment.GetEnvironmentVariable("O365COMWRAPPER_TEST_REFRESH_INPUT")!;
    var settings = new Settings
    {
        Conversion = new() { AllowedInputDirectory = Path.GetDirectoryName(input)!, OutputDirectory = Path.Combine(Path.GetDirectoryName(input)!, "exports"), ReadinessTimeoutSeconds = 1 },
        LibreOffice = new() { ExecutablePath = Environment.ProcessPath! }
    };
    using var server = new DiagnosticServer(new Log(new LogSettings { Directory = comLogDirectory }), false, settings);
    server.Run(false, 2); return 0;
}
if (args.FirstOrDefault() == "--com-client-export")
{
    try { DiagnosticServer.ProbeTextRefresh(Environment.GetEnvironmentVariable("O365COMWRAPPER_TEST_REFRESH_INPUT")!); return 0; }
    catch (Exception ex) { Console.Error.WriteLine(ex); return 1; }
}
if (args.FirstOrDefault() is "--com-server" or "--com-server-adminopt" or "--com-server-version")
{
    using var server = new DiagnosticServer(new Log(new LogSettings { Directory = comLogDirectory }), false);
    server.Run(false, 2, args[0] == "--com-server-adminopt" ? ComHostMode.ElevatedDiagnostics : args[0] == "--com-server-version" ? ComHostMode.Diagnostics : ComHostMode.Activation,
        diagnosticExcelVersion: args[0] == "--com-server-version" ? "16.0" : null); return 0;
}
if (args.FirstOrDefault() is "--com-client" or "--com-client-version")
{
    try { DiagnosticServer.Probe(false, args[0] == "--com-client-version" ? "16.0" : null); return 0; }
    catch (Exception ex) { Console.Error.WriteLine(ex); return 1; }
}
if (args.FirstOrDefault() == "--com-server-default-quit")
{
    using var server = new DiagnosticServer(new Log(new LogSettings { Directory = comLogDirectory }), false);
    var thread = ComHostTestControl.GetCurrentThreadId();
    using var stop = new System.Threading.Timer(_ => ComHostTestControl.PostQuit(thread), null, 2000, 100);
    server.Run(false, mode: ComHostMode.Diagnostics); return 0;
}
if (args.FirstOrDefault() == "--echo-arguments") { File.WriteAllText(args[1], JsonSerializer.Serialize(args.Skip(2).ToArray())); return 0; }
if (args.FirstOrDefault() == "--timeout-test") { File.WriteAllText(args[1], Environment.ProcessId.ToString()); Thread.Sleep(10000); return 0; }
if (args.FirstOrDefault() == "--exit-code") return int.Parse(args[1], System.Globalization.CultureInfo.InvariantCulture);
if (args.FirstOrDefault() == "--calc")
{
    using var workbook = SpreadsheetDocument.Open(args[1], false);
    using var process = Process.GetCurrentProcess();
    File.WriteAllText(args[1] + ".receipt.json", JsonSerializer.Serialize(new { arguments = args, sid = Elevation.CurrentSid(), session = process.SessionId, elevated = Security.IsAdministrator() }));
    return 0;
}
var failures = 0;
var passed = 0;
void Check(bool condition, string message = "Assertion failed") { if (!condition) throw new Exception(message); }
void Throws<T>(Action action) where T : Exception { try { action(); } catch (T) { return; } throw new Exception("Expected " + typeof(T).Name); }
void Test(string name, Action action)
{
    try { action(); passed++; Console.WriteLine("PASS " + name); }
    catch (Exception ex) { failures++; Console.WriteLine("FAIL " + name + ": " + ex); }
}
DataRow[] Parse(string text) => DelimitedParser.Read(new StringReader(text)).ToArray();
var run = Path.Combine(root, Guid.NewGuid().ToString("N")); Directory.CreateDirectory(run);
Process StartComPeer(string argument, string directory)
{
    var start = new ProcessStartInfo(Environment.ProcessPath!) { ArgumentList = { argument }, UseShellExecute = false, RedirectStandardOutput = true, RedirectStandardError = true, CreateNoWindow = true };
    start.Environment["O365COMWRAPPER_TEST_LOG_DIRECTORY"] = directory;
    return Process.Start(start)!;
}
ConversionSettings Config() => new() { AllowedInputDirectory = run, OutputDirectory = Path.Combine(run, "out"), ReadinessTimeoutSeconds = 1 };
string Source(string text) { var path = Path.Combine(run, Guid.NewGuid().ToString("N") + " Ä.html"); File.WriteAllText(path, text, new UnicodeEncoding(false, true, true)); return path; }
XDocument Sheet(string output) { using var zip = ZipFile.OpenRead(output); using var stream = zip.GetEntry("xl/worksheets/sheet1.xml")!.Open(); return XDocument.Load(stream, LoadOptions.PreserveWhitespace); }
XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

void WithTempContext(string user, string session, Action action)
{
    var previousTemp = Environment.GetEnvironmentVariable("TEMP");
    var previousLocal = Environment.GetEnvironmentVariable("LOCALAPPDATA");
    var local = Path.Combine(run, "rds-profiles", user, "AppData", "Local");
    Directory.CreateDirectory(Path.Combine(local, "Temp", session));
    try
    {
        Environment.SetEnvironmentVariable("LOCALAPPDATA", local);
        Environment.SetEnvironmentVariable("TEMP", Path.Combine(local, "Temp", session));
        action();
    }
    finally
    {
        Environment.SetEnvironmentVariable("TEMP", previousTemp);
        Environment.SetEnvironmentVariable("LOCALAPPDATA", previousLocal);
    }
}
string TempEmsSource(string directory)
{
    Directory.CreateDirectory(directory);
    var file = Path.Combine(directory, "Suchliste Ä " + Guid.NewGuid().ToString("N") + ".html");
    File.WriteAllText(file, "Kennung|Wert|\r\n00123|Benutzerdaten|\r\n", new UnicodeEncoding(false, true, true));
    return file;
}

Test("x86 process", () => Check(IntPtr.Size == 4));
Test("export activation permits administrator and standard tokens while diagnostics remain explicit", () =>
{
    DiagnosticServer.ValidateHostMode(true, ComHostMode.Activation);
    DiagnosticServer.ValidateHostMode(false, ComHostMode.Activation);
    Throws<UnauthorizedAccessException>(() => DiagnosticServer.ValidateHostMode(true, ComHostMode.Diagnostics));
    DiagnosticServer.ValidateHostMode(true, ComHostMode.ElevatedDiagnostics);
    DiagnosticServer.ValidateHostMode(false, ComHostMode.Diagnostics);
    Throws<ArgumentOutOfRangeException>(() => DiagnosticServer.ValidateHostMode(false, (ComHostMode)999));
});
Test("diagnostic timeout defaults, boundaries and command separation", () =>
{
    Check(DiagnosticArguments.DefaultIdleSeconds(ComHostMode.Activation) == 30);
    Check(DiagnosticArguments.DefaultIdleSeconds(ComHostMode.Diagnostics) == 600);
    Check(DiagnosticArguments.DefaultIdleSeconds(ComHostMode.ElevatedDiagnostics) == 600);
    var parsed = DiagnosticArguments.Extract(["--diagnose", "--excel", "--idle-timeout-seconds", "900", "--allow-elevated-diagnostics"]);
    Check(parsed.IdleSeconds == 900 && parsed.Arguments.SequenceEqual(new[] { "--diagnose", "--excel", "--allow-elevated-diagnostics" }));
    foreach (var value in new[] { "0", "-1", "3601", "1.5", "not-a-number" })
        Throws<ArgumentException>(() => DiagnosticArguments.Extract(["--diagnose", "--idle-timeout-seconds", value]));
    Throws<ArgumentException>(() => DiagnosticArguments.Extract(["--diagnose", "--idle-timeout-seconds"]));
    Throws<ArgumentException>(() => DiagnosticArguments.Extract(["--probe", "--idle-timeout-seconds", "900"]));
    Throws<ArgumentException>(() => DiagnosticArguments.Extract(["-Embedding", "--idle-timeout-seconds", "900"]));
    Throws<ArgumentException>(() => DiagnosticArguments.Extract(["--diagnose", "--idle-timeout-seconds", "2", "--idle-timeout-seconds", "3"]));
});
Test("Excel version override is explicit and confined to manual Excel diagnostics", () =>
{
    var parsed = DiagnosticArguments.ExtractExcelVersion(["--diagnose", "--excel", "--diagnostic-excel-version", "16.0", "--idle-timeout-seconds", "3"]);
    Check(parsed.ExcelVersion == "16.0" && DiagnosticArguments.Extract(parsed.Arguments).IdleSeconds == 3);
    Check(DiagnosticArguments.ExtractExcelVersion(["--diagnose", "--excel"]).ExcelVersion is null);
    foreach (var command in new[] { "--probe", "--status", "--register", "-Embedding" })
        Throws<ArgumentException>(() => DiagnosticArguments.ExtractExcelVersion([command, "--excel", "--diagnostic-excel-version", "16.0"]));
    Throws<ArgumentException>(() => DiagnosticArguments.ExtractExcelVersion(["--diagnose", "--diagnostic-excel-version", "16.0"]));
    foreach (var value in new[] { "0.1.5", "16", "16,0", "17.0", "" })
        Throws<ArgumentException>(() => DiagnosticArguments.ExtractExcelVersion(["--diagnose", "--excel", "--diagnostic-excel-version", value]));
    Throws<ArgumentException>(() => DiagnosticArguments.ExtractExcelVersion(["--diagnose", "--excel", "--diagnostic-excel-version"]));
    Throws<ArgumentException>(() => DiagnosticArguments.ExtractExcelVersion(["--diagnose", "--excel", "--diagnostic-excel-version", "16.0", "--diagnostic-excel-version", "16.0"]));
    using var server = new DiagnosticServer(new Log(new LogSettings { Directory = Path.Combine(run, "override-rejection") }), false);
    Throws<ArgumentException>(() => server.Run(false, mode: ComHostMode.Activation, diagnosticExcelVersion: "16.0"));
    Throws<ArgumentException>(() => server.Run(false, mode: ComHostMode.Diagnostics, diagnosticExcelVersion: "17.0"));
});
Test("diagnostic A1 single cells and rectangles normalize absolute and reversed addresses", () =>
{
    Check(DiagnosticRangeAddress.Parse("$a$1").ToString() == "A1");
    Check(DiagnosticRangeAddress.Parse("D4:B2") == new DiagnosticRangeAddress(2, 2, 4, 4));
    Check(DiagnosticRangeAddress.Parse("B2", "$d$4").ToString() == "B2:D4");
    Check(DiagnosticRangeAddress.Parse("XFD1048576") == new DiagnosticRangeAddress(1048576, 16384, 1048576, 16384));
});
Test("diagnostic A1 complete row and column references stay within workbook limits", () =>
{
    Check(DiagnosticRangeAddress.Parse("B:D") == new DiagnosticRangeAddress(1, 2, 1048576, 4));
    Check(DiagnosticRangeAddress.Parse("4:2") == new DiagnosticRangeAddress(2, 1, 4, 16384));
    Check(DiagnosticRangeAddress.Parse("$A:$XFD").ToString() == "A1:XFD1048576");
});
Test("diagnostic A1 rejects formulas, names, unsupported operators and out of bounds addresses", () =>
{
    foreach (var value in new[] { "", " ", "A", "1", "A0", "A01", "A1048577", "XFE1", "A1:B", "A1:B2:C3", "A1,B2", "A1 B2", "=A1", "Sheet1!A1", "DefinedName", "R1C1", new string('A', 65) })
        Throws<ArgumentException>(() => DiagnosticRangeAddress.Parse(value));
});
Test("parser EMS 39 columns plus terminator", () =>
{
    var text = string.Join('|', Enumerable.Range(1, 39).Select(i => "Spalte " + i)) + "|\r\n" + string.Join('|', Enumerable.Range(1, 39).Select(i => "Wert " + i)) + "|\r\n";
    var result = Converter.Convert(Source(text), Config()); Check(result.Columns == 39 && result.Rows == 2);
});
Test("quotes, embedded pipe, empty fields, multiline CRLF and umlauts", () =>
{
    var rows = Parse("A|B|C|\r\n\"Ä|Ö\"|\"a\"\"b\r\nc\"||\r\n");
    Check(rows.Length == 2 && rows[1].Cells.SequenceEqual(new[] { "Ä|Ö", "a\"b\r\nc", "", "" })); Check(rows[1].TrailingDelimiter);
});
Test("malformed quotes and post-quote text", () => { Throws<InvalidDataException>(() => Parse("\"unterminated")); Throws<InvalidDataException>(() => Parse("\"a\"x|b")); Throws<InvalidDataException>(() => Parse("ab\"c")); });
Test("EMS unescaped inner quotes preserve text and column boundaries", () =>
{
    var text = "\"Kennung\"|\"Name\"|\r\n\"00123\"|\"Einrichtung \"Haus Beispiel\"\"|\r\n";
    var rows = DelimitedParser.Read(new StringReader(text), allowUnescapedQuotes: true).ToArray();
    Check(rows.Length == 2 && rows[1].Cells.SequenceEqual(new[] { "00123", "Einrichtung \"Haus Beispiel\"", "" }));
    Check(rows[1].Line == 2 && rows[1].TrailingDelimiter);
    var result = Converter.Convert(Source(text), Config());
    Check(result.Rows == 2 && result.Columns == 2);
    Check(Sheet(result.OutputPath).Descendants(ns + "t").Select(x => x.Value)
        .SequenceEqual(new[] { "Kennung", "Name", "00123", "Einrichtung \"Haus Beispiel\"" }));
});
Test("EMS quote compatibility retains RFC escaping, embedded pipes and multiline records", () =>
{
    var text = "\"Ä|Ö\"|\"a\"\"b\r\nc\"|\"Text \"innen\" Ende\"|\r\n\"letzte \"Anmerkung\"\"";
    var rows = DelimitedParser.Read(new StringReader(text), allowUnescapedQuotes: true).ToArray();
    Check(rows.Length == 2 && rows[0].Cells.SequenceEqual(new[] { "Ä|Ö", "a\"b\r\nc", "Text \"innen\" Ende", "" }));
    Check(rows[1].Line == 3 && rows[1].Cells.Single() == "letzte \"Anmerkung\"");
    foreach (var invalid in new[] { "\"unterminated", "\"a\"x|b", "ab\"c", "\"Text \"innen\" Ende" })
        Throws<InvalidDataException>(() => DelimitedParser.Read(new StringReader(invalid), allowUnescapedQuotes: true).ToArray());
    Throws<InvalidDataException>(() => DelimitedParser.Read(new StringReader("\"Text \"" + new string('a', 32768) + "\"|"), allowUnescapedQuotes: true).ToArray());
});
if (Environment.GetEnvironmentVariable("O365COMWRAPPER_TEST_EMS_REPORT") is { Length: > 0 } reportPath)
Test("supplied EMS report converts every cell without text loss", () =>
{
    var original = File.ReadAllLines(reportPath, Encoding.Unicode);
    var expected = original.Select(line => System.Text.RegularExpressions.Regex.Matches(line, "(?:^|\\|)\"(.*?)\"(?=\\||$)")
        .Select(match => match.Groups[1].Value).ToArray()).ToArray();
    Check(expected.All(row => row.Length == 38));
    var result = Converter.Convert(Source(File.ReadAllText(reportPath, Encoding.Unicode)), Config());
    Check(result.Rows == expected.Length && result.Columns == expected[0].Length);
    var actual = Sheet(result.OutputPath).Descendants(ns + "row").ToArray();
    for (var i = 0; i < expected.Length; i++)
        Check(actual[i].Descendants(ns + "t").Select(x => x.Value).SequenceEqual(expected[i]), $"Cell text differs in row {i + 1}");
    using var document = SpreadsheetDocument.Open(result.OutputPath, false);
    Check(!new OpenXmlValidator().Validate(document).Any());
    Console.WriteLine($"Verified EMS report: {result.Rows} rows, {result.Columns} columns; {result.OutputPath}");
});
Test("field count reports physical line", () =>
{
    var file = Source("a|b|\r\n\"multi\r\nline\"|x|\r\ny|\r\n");
    try { Converter.Convert(file, Config()); throw new Exception("Expected error"); }
    catch (InvalidDataException ex) { Check(ex.Message.Contains("Zeile 4"), ex.Message); }
});
Test("real empty last column preserved if not consistently delimited", () =>
{
    var result = Converter.Convert(Source("A|B|\r\nx|y|\"\"\r\n"), Config()); Check(result.Columns == 3);
});
Test("empty useful column preserved before consistent terminator", () => { var result = Converter.Convert(Source("A|B||\r\nx|y||\r\n"), Config()); Check(result.Columns == 3); });
Test("XLSX preserves text and avoids formulas", () =>
{
    var values = new[] { "LS1192015", "24-67152", "060205*Laugen", "00:00", "15.12.2026", "723,34", "001", "=1+1", "+SUM(A1)", "-2", "@cmd", "  Äöß  ", "mehr\r\nzeilig", "_x0041_" };
    string Quote(string s) => "\"" + s.Replace("\"", "\"\"") + "\"";
    var input = Source(string.Join('|', values.Select(Quote)) + "|\r\n"); var before = File.ReadAllBytes(input);
    var result = Converter.Convert(input, Config()); var sheet = Sheet(result.OutputPath);
    var cells = sheet.Descendants(ns + "c").ToArray(); Check(cells.Length == values.Length);
    Check(cells.All(c => (string?)c.Attribute("t") == "inlineStr")); Check(!sheet.Descendants(ns + "f").Any());
    Check(cells.Take(values.Length - 1).Select(c => c.Descendants(ns + "t").Single().Value).SequenceEqual(values[..^1]));
    Check(cells[^1].Value == "_x005F_x0041_"); Check(File.ReadAllBytes(input).SequenceEqual(before));
    Check(sheet.Descendants(ns + "pane").Single().Attribute("state")!.Value == "frozen");
    Check(sheet.Descendants(ns + "autoFilter").Single().Attribute("ref")!.Value == "A1:N1");
    Check(sheet.Descendants(ns + "col").All(c => double.Parse(c.Attribute("width")!.Value, System.Globalization.CultureInfo.InvariantCulture) <= Config().MaxColumnWidth));
    using var zip = ZipFile.OpenRead(result.OutputPath);
    foreach (var entry in zip.Entries) { using var stream = entry.Open(); XDocument.Load(stream); }
    using var document = SpreadsheetDocument.Open(result.OutputPath, false);
    var errors = new OpenXmlValidator().Validate(document).ToArray();
    Check(errors.Length == 0, string.Join("; ", errors.Select(e => e.Description)));
});
Test("explicit de-DE decimal and date rules", () =>
{
    var config = Config(); config.AllColumnsAsText = false; config.ColumnTypes = new() { ["1"] = "Decimal", ["2"] = "Date" };
    var result = Converter.Convert(Source("Betrag|Datum|\r\n723,34|15.12.2026|\r\n"), config);
    var cells = Sheet(result.OutputPath).Descendants(ns + "row").Skip(1).Single().Elements(ns + "c").ToArray();
    Check(cells[0].Element(ns + "v")!.Value == "723.34"); Check((string?)cells[1].Attribute("s") == "3");
    Throws<InvalidDataException>(() => Converter.Convert(Source("Betrag|Datum|\r\nfalsch|15.12.2026|\r\n"), config));
});
Test("invalid BOM, UTF16, illegal XML and cell limits rejected", () =>
{
    var file = Path.Combine(run, "bad.html"); File.WriteAllText(file, "a|b"); Throws<InvalidDataException>(() => Converter.Convert(file, Config()));
    File.WriteAllBytes(file, [0xff, 0xfe, 0x41]); Throws<InvalidDataException>(() => Converter.Convert(file, Config()));
    Throws<System.Xml.XmlException>(() => Converter.Convert(Source("a\u0001|b"), Config()));
    Throws<InvalidDataException>(() => Parse("\"" + new string('a', 32768) + "\""));
});
Test("path, size, settings restrictions", () =>
{
    var config = Config(); var file = Source("a|b"); config.MaxInputBytes = 2; Throws<InvalidDataException>(() => Converter.Convert(file, config));
    Throws<InvalidDataException>(() => Converter.Convert(Path.Combine(root, "other.html"), Config()));
    var settings = new Settings(); settings.Registration.RequireBackup = false; Throws<InvalidDataException>(settings.Validate);
    settings = new Settings(); settings.Conversion.ColumnTypes["1"] = "Decimal"; Throws<InvalidDataException>(settings.Validate);
});
Test("standard EMS roots accept session TEMP and legacy location including preserved configuration", () =>
{
    WithTempContext("UserA", "111", () =>
    {
        var config = new ConversionSettings();
        var roots = config.ResolveAllowedInputDirectories(); Check(roots.Length == 2);
        var session = Settings.Resolve(ConversionSettings.SessionInputDirectory);
        var legacy = Settings.Resolve(ConversionSettings.LegacyInputDirectory);
        Check(roots.Contains(session) && roots.Contains(legacy));
        foreach (var directory in new[] { session, legacy })
        {
            var result = Converter.Convert(TempEmsSource(directory), config);
            Check(result.Rows == 2 && result.Columns == 2 && File.Exists(result.OutputPath));
        }
        config.AllowedInputDirectory = ConversionSettings.LegacyInputDirectory;
        Check(Converter.Convert(TempEmsSource(session), config).Rows == 2, "Existing legacy template does not accept session TEMP");
    });
});
Test("EMS roots and output paths resolve per user and session without cached profile state", () =>
{
    var config = new ConversionSettings(); string? firstInput = null, firstOutput = null;
    WithTempContext("UserA", "111", () =>
    {
        firstInput = TempEmsSource(Settings.Resolve(ConversionSettings.SessionInputDirectory));
        firstOutput = Converter.Convert(firstInput, config).OutputPath;
        Check(firstOutput.StartsWith(Environment.GetEnvironmentVariable("LOCALAPPDATA")!, StringComparison.OrdinalIgnoreCase));
    });
    WithTempContext("UserB", "112", () =>
    {
        var input = TempEmsSource(Settings.Resolve(ConversionSettings.SessionInputDirectory));
        var output = Converter.Convert(input, config).OutputPath;
        Check(output.StartsWith(Environment.GetEnvironmentVariable("LOCALAPPDATA")!, StringComparison.OrdinalIgnoreCase));
        Check(Path.GetDirectoryName(output) != Path.GetDirectoryName(firstOutput));
        try { Converter.Convert(firstInput!, config); throw new Exception("Other user's path was accepted"); }
        catch (InvalidDataException ex)
        {
            Check(ex.Message.Contains(firstInput!) && ex.Message.Contains(Settings.Resolve(ConversionSettings.SessionInputDirectory)), "Path diagnostic does not show source and allowed root");
        }
    });
});
Test("custom input root stays exclusive and does not permit TEMP, siblings or traversal", () =>
{
    WithTempContext("UserC", "113", () =>
    {
        var custom = Path.Combine(run, "custom-ems");
        var config = new ConversionSettings { AllowedInputDirectory = custom, OutputDirectory = Path.Combine(run, "custom-out") };
        Check(config.ResolveAllowedInputDirectories().SequenceEqual(new[] { custom }));
        Check(Converter.Convert(TempEmsSource(custom), config).Rows == 2);
        Throws<InvalidDataException>(() => Converter.Convert(TempEmsSource(Settings.Resolve(ConversionSettings.SessionInputDirectory)), config));
        Throws<InvalidDataException>(() => Converter.Convert(TempEmsSource(custom + "-sibling"), config));
        Throws<InvalidDataException>(() => Converter.Convert(Path.Combine(custom, "..", "outside.html"), config));
        Throws<InvalidDataException>(() => Converter.Convert(Path.Combine(custom, "input.txt"), config));
        Throws<InvalidDataException>(() => Converter.Convert(Path.Combine(custom, "input.html:stream"), config));
    });
});
Test("parallel conversion output collision isolation", () =>
{
    var outputs = Enumerable.Range(0, 4).Select(_ => Task.Run(() => Converter.Convert(Source("a|b|\r\nx|y|\r\n"), Config()).OutputPath)).ToArray();
    Task.WaitAll(outputs); Check(outputs.Select(t => t.Result).Distinct().Count() == 4); Check(!Directory.EnumerateFiles(Config().OutputDirectory, "*.tmp").Any());
});
Test("source readiness retry and bounded lock timeout", () =>
{
    var file = Source("a|b|\r\nx|y|\r\n");
    var locked = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.None);
    var release = Task.Run(() => { Thread.Sleep(350); locked.Dispose(); });
    var converted = Converter.Convert(file, Config()); release.GetAwaiter().GetResult(); Check(converted.Columns == 2);
    using var lockedAgain = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.None);
    var watch = Stopwatch.StartNew(); Throws<IOException>(() => Converter.Convert(file, Config())); Check(watch.Elapsed.TotalSeconds < 3);
});

var address = new Address(@"CLSID\{TEST}\LocalServer32", "");
Dictionary<Address, RawValue> Desired() => new() { [address] = RawValue.Text("wrapper"), [new(address.Key, "owner")] = RawValue.Text("mine") };
Test("registry empty state apply and restore removes newly created keys", () =>
{
    var store = new MemoryRegistry(); var transaction = new RegistryTransaction(store); var backup = transaction.Prepare("wrapper.exe", "diagnostic", Desired());
    transaction.Apply(backup); Check(transaction.IsInstalled(backup)); transaction.Restore(backup); Check(store.Values.Count == 0 && store.Keys.Count == 0);
});
Test("registry foreign raw types survive backup and restore", () =>
{
    var store = new MemoryRegistry(); var original = new RawValue(3, Convert.ToBase64String(new byte[] { 0, 1, 0, 255 })); store.Set(address, original);
    var transaction = new RegistryTransaction(store); var backup = BackupCodec.Decode(BackupCodec.Encode(transaction.Prepare("wrapper.exe", "diagnostic", Desired())));
    transaction.Apply(backup); transaction.Restore(backup); Check(store.Read(address) == original && store.KeyExists(address.Key));
});
Test("registry repeated registration preserves original backup", () =>
{
    var store = new MemoryRegistry(); store.Set(address, RawValue.Text("Excel")); var transaction = new RegistryTransaction(store);
    var backup = transaction.Prepare("wrapper.exe", "diagnostic", Desired()); transaction.Apply(backup); Check(transaction.IsInstalled(backup));
    Check(backup.Changes[0].Before == RawValue.Text("Excel")); Throws<RegistryConflictException>(() => transaction.Apply(backup));
});
Test("backup integrity rejects damaged payload", () =>
{
    var backup = new RegistryTransaction(new MemoryRegistry()).Prepare("wrapper.exe", "diagnostic", Desired());
    var envelope = JsonSerializer.Deserialize<BackupEnvelope>(BackupCodec.Encode(backup))!;
    Throws<InvalidDataException>(() => BackupCodec.Decode(JsonSerializer.Serialize(envelope with { Payload = envelope.Payload + " " })));
});
Test("registry partial failure rolls back", () =>
{
    var store = new MemoryRegistry { FailSetNumber = 2 }; var transaction = new RegistryTransaction(store); var backup = transaction.Prepare("wrapper.exe", "diagnostic", Desired());
    Throws<IOException>(() => transaction.Apply(backup)); Check(store.Values.Count == 0 && store.Keys.Count == 0);
});
Test("registry incomplete rollback is explicit", () =>
{
    var store = new MemoryRegistry { FailSetNumber = 2, FailRollback = true }; var transaction = new RegistryTransaction(store);
    Throws<AggregateException>(() => transaction.Apply(transaction.Prepare("wrapper.exe", "diagnostic", Desired())));
});
Test("restore detects foreign changes before writing", () =>
{
    var store = new MemoryRegistry(); var transaction = new RegistryTransaction(store); var backup = transaction.Prepare("wrapper.exe", "diagnostic", Desired());
    transaction.Apply(backup); store.Set(address, RawValue.Text("someone else"));
    Throws<RegistryConflictException>(() => transaction.Restore(backup)); Check(store.Read(new(address.Key, "owner")) == RawValue.Text("mine"));
});
Test("restore preserves unrelated values in original existing key", () =>
{
    var store = new MemoryRegistry(); store.Set(new(address.Key, "unrelated"), RawValue.Text("keep")); var transaction = new RegistryTransaction(store);
    var backup = transaction.Prepare("wrapper.exe", "diagnostic", Desired()); transaction.Apply(backup); transaction.Restore(backup);
    Check(store.Read(new(address.Key, "unrelated")) == RawValue.Text("keep"));
});
Test("logging rotation, retention, oversized events and separate concurrent runs", () =>
{
    var directory = Path.Combine(run, "rotation"); Directory.CreateDirectory(directory);
    var old = Path.Combine(directory, "old.jsonl"); File.WriteAllText(old, "old"); File.SetLastWriteTimeUtc(old, DateTime.UtcNow.AddDays(-2));
    var settings = new LogSettings { Directory = directory, RetentionDays = 1, MaxFileSizeMB = 1 };
    var first = new Log(settings); var second = new Log(settings);
    Parallel.Invoke(() => { for (var i = 0; i < 120; i++) first.Write("test", new { text = new string('a', 10000) }); }, () => second.Write("other", new { text = "different run" }));
    first.Write("oversized", new { text = new string('a', 1100000) });
    var files = Directory.GetFiles(directory, "*.jsonl"); Check(!File.Exists(old) && files.Length >= 3);
    Check(files.All(f => new FileInfo(f).Length <= 1024 * 1024));
    foreach (var line in files.SelectMany(File.ReadLines)) { using var json = JsonDocument.Parse(line); Check(json.RootElement.GetProperty("correlation").GetString()!.Length == 32); }
});
var installationExe = @"C:\Program Files (x86)\Wrapper Test Ä\o365ComWrapper.exe";
RegistrationCoordinator Coordinator(MemoryRegistry machine, MemoryRegistry? user = null, Action<string, object?>? audit = null, IBackupRepository? repository = null, string? exe = null)
{
    repository ??= new FileBackupRepository(Path.Combine(run, "backups-" + Guid.NewGuid().ToString("N")), p => Directory.CreateDirectory(p), _ => { });
    return new(machine, user ?? new MemoryRegistry(), repository, exe ?? installationExe, audit ?? ((_, _) => { }));
}
Test("registration lifecycle with durable verified backup and minimal value changes", () =>
{
    var machine = new MemoryRegistry();
    var dir = Path.Combine(run, "lifecycle-backups");
    var repository = new FileBackupRepository(dir, p => Directory.CreateDirectory(p), _ => { });
    var events = new List<string>();
    var coordinator = Coordinator(machine, audit: (name, _) => events.Add(name), repository: repository);
    var outcome = coordinator.Register(false, false);
    Check(!outcome.AlreadyInstalled && machine.Values.Count == 3 && events.SequenceEqual(new[] { "Registry.Before", "Registry.After" }));
    var saved = File.ReadAllBytes(Path.Combine(dir, outcome.BackupId + ".json"));
    var original = repository.Load(outcome.BackupId);
    Check(original.Changes.All(c => c.Before is null) && original.Scope == "LocalMachine" && original.View == "Registry32" && original.Machine == Environment.MachineName);
    Check(original.CreatedUtc.Offset == TimeSpan.Zero && original.Executable == installationExe);
    var repeated = coordinator.Register(false, false);
    Check(repeated.AlreadyInstalled && repeated.BackupId == outcome.BackupId && Directory.GetFiles(dir, "*.json").Count(f => !Path.GetFileName(f).StartsWith('.')) == 1);
    Check(File.ReadAllBytes(Path.Combine(dir, outcome.BackupId + ".json")).SequenceEqual(saved));
    coordinator.Unregister(false);
    Check(machine.Values.Count == 0 && machine.Keys.Count == 0 && events.Contains("Restore.After"));
    coordinator.Restore(outcome.BackupId); // A fully restored backup is safely repeatable.
});
Test("foreign registration takeover needs explicit opt-in and preserves unrelated data", () =>
{
    var machine = new MemoryRegistry(); var clsid = RegistrationService.DiagnosticClsid;
    var server = new Address(@"CLSID\" + clsid + @"\LocalServer32", "");
    machine.Set(server, RawValue.Text("foreign.exe")); machine.Set(new(server.Key, "untouched"), RawValue.Text("preserve"));
    var coordinator = Coordinator(machine);
    Throws<RegistryConflictException>(() => coordinator.Register(false, false)); Check(machine.Read(server) == RawValue.Text("foreign.exe"));
    coordinator.Register(false, true); coordinator.Unregister(false);
    Check(machine.Read(server) == RawValue.Text("foreign.exe") && machine.Read(new(server.Key, "untouched")) == RawValue.Text("preserve"));
    var excel = Coordinator(new MemoryRegistry()); Throws<RegistryConflictException>(() => excel.Register(true, false));
});
Test("Excel CurVer and versioned ProgID are verified, backed up and removed on restore", () =>
{
    var machine = new MemoryRegistry(); var directory = Path.Combine(run, "excel-curver-backups");
    var repository = new FileBackupRepository(directory, p => Directory.CreateDirectory(p), _ => { });
    var coordinator = Coordinator(machine, repository: repository);
    var result = coordinator.Register(true, true);
    Check(machine.Values.Count == 5);
    Check(machine.Read(new(@"Excel.Application\CurVer", "")) == RawValue.Text("Excel.Application.16"));
    Check(machine.Read(new(@"Excel.Application.16\CLSID", "")) == RawValue.Text(RegistrationService.ExcelClsid));
    var backup = repository.Load(result.BackupId);
    Check(backup.SchemaVersion == 2 && backup.Changes.Length == 5 && backup.Changes.All(c => c.Before is null));
    coordinator.VerifyResolution(true);
    coordinator.Unregister(true);
    Check(machine.Values.Count == 0 && machine.Keys.Count == 0);
});
Test("existing CurVer data is preserved and per-user versioned aliases block takeover", () =>
{
    var machine = new MemoryRegistry(); var user = new MemoryRegistry();
    var curVer = new Address(@"Excel.Application\CurVer", "");
    var versioned = new Address(@"Excel.Application.16\CLSID", "");
    var originalVersioned = RawValue.Text("{11111111-2222-3333-4444-555555555555}");
    machine.Set(curVer, RawValue.Text("Excel.Application.12")); machine.Set(versioned, originalVersioned);
    var coordinator = Coordinator(machine, user); coordinator.Register(true, true); coordinator.Unregister(true);
    Check(machine.Read(curVer) == RawValue.Text("Excel.Application.12") && machine.Read(versioned) == originalVersioned);
    user.Keys.Add("Excel.Application.16");
    Throws<RegistryConflictException>(() => Coordinator(machine, user).Register(true, true));
});
Test("old three-value Excel backups remain restorable and require clean re-registration", () =>
{
    var machine = new MemoryRegistry(); var directory = Path.Combine(run, "legacy-excel-backups");
    var repository = new FileBackupRepository(directory, p => Directory.CreateDirectory(p), _ => { });
    var id = Guid.NewGuid().ToString("N");
    var legacy = new RegistryTransaction(machine).Prepare(installationExe, "excel", RegistrationService.Desired(true, installationExe, id, 1), id) with { Version = "0.1.1" };
    // Emulate the exact older JSON payload, without the newly introduced schema property.
    var payloadObject = JsonSerializer.SerializeToNode(legacy, Settings.Json)!.AsObject(); payloadObject.Remove("SchemaVersion");
    var payload = payloadObject.ToJsonString(Settings.Json);
    var checksum = Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(Encoding.UTF8.GetBytes(payload)));
    Directory.CreateDirectory(directory);
    var path = Path.Combine(directory, id + ".json");
    File.WriteAllText(path, JsonSerializer.Serialize(new BackupEnvelope(payload, checksum), Settings.Json));
    var originalBytes = File.ReadAllBytes(path);
    Check(repository.Load(id).SchemaVersion == 1);
    new RegistryTransaction(machine).Apply(legacy); repository.Track(legacy);
    var coordinator = Coordinator(machine, repository: repository);
    Throws<RegistryConflictException>(() => coordinator.Register(true, true));
    Check(File.ReadAllBytes(path).SequenceEqual(originalBytes));
    coordinator.Restore(id);
    Check(machine.Values.Count == 0 && machine.Keys.Count == 0);
    var updated = coordinator.Register(true, true);
    Check(updated.BackupId != id && repository.Load(updated.BackupId).SchemaVersion == 2);
    Check(File.ReadAllBytes(path).SequenceEqual(originalBytes));
});
Test("interrupted installation without owner marker retains the first original backup", () =>
{
    var machine = new MemoryRegistry(); var directory = Path.Combine(run, "interrupted-backups");
    var repository = new FileBackupRepository(directory, p => Directory.CreateDirectory(p), _ => { });
    var coordinator = Coordinator(machine, repository: repository);
    var installed = coordinator.Register(false, false);
    machine.Set(new(@"CLSID\" + RegistrationService.DiagnosticClsid + @"\LocalServer32", RegistrationCoordinator.OwnerName), null);
    Throws<RegistryConflictException>(() => coordinator.Register(false, true));
    Check(repository.FindActive("diagnostic") == installed.BackupId && Directory.GetFiles(directory, "*.json").Count(f => !Path.GetFileName(f).StartsWith('.')) == 1);
    coordinator.Restore(installed.BackupId);
    Check(repository.FindActive("diagnostic") is null && machine.Values.Count == 0);
});
Test("legacy wrapper state without owner or journal is never backed up as the original", () =>
{
    var machine = new MemoryRegistry();
    var server = new Address(@"CLSID\" + RegistrationService.DiagnosticClsid + @"\LocalServer32", "");
    machine.Set(server, RawValue.Text("\"" + installationExe + "\" -Embedding"));
    Throws<RegistryConflictException>(() => Coordinator(machine).Register(false, true));
    Check(machine.Values.Count == 1);
});
Test("HKCU shadows and InprocServer32 stop installation before backup or mutation", () =>
{
    var machine = new MemoryRegistry(); var user = new MemoryRegistry(); user.Keys.Add(RegistrationService.DiagnosticProgId);
    Throws<RegistryConflictException>(() => Coordinator(machine, user).Register(false, true)); Check(machine.Values.Count == 0);
    user.Keys.Clear(); machine.Keys.Add(@"CLSID\" + RegistrationService.DiagnosticClsid + @"\InprocServer32");
    Throws<RegistryConflictException>(() => Coordinator(machine, user).Register(false, true)); Check(machine.Values.Count == 0);
});
Test("HKCR branch selection does not invent machine values below HKCU shadows", () =>
{
    var machine = new MemoryRegistry(); var user = new MemoryRegistry();
    foreach (var pair in RegistrationService.Desired(true, installationExe, Guid.NewGuid().ToString("N"))) machine.Set(pair.Key, pair.Value);
    var resolver = new EffectiveRegistration(machine, user);
    Check(resolver.Resolve("Excel.Application").LocalServer!.Contains(installationExe));
    user.Keys.Add("Excel.Application"); Check(resolver.Resolve("Excel.Application").Clsid is null);
    user.Keys.Clear(); user.Keys.Add(@"CLSID\" + RegistrationService.ExcelClsid);
    Check(resolver.Resolve("Excel.Application").LocalServer is null);
    user.Keys.Clear(); user.Keys.Add(@"CLSID\{00000000-0000-0000-0000-000000000001}");
    Check(resolver.Resolve("Excel.Application").LocalServer is not null);
});
Test("activation redirects and AppID services block a misleading LocalServer takeover", () =>
{
    var machine = new MemoryRegistry(); var classKey = @"CLSID\" + RegistrationService.DiagnosticClsid;
    machine.Keys.Add(classKey + @"\TreatAs");
    Throws<RegistryConflictException>(() => Coordinator(machine).Register(false, true)); Check(machine.Values.Count == 0);
    machine.Keys.Clear();
    var appId = "{EB855E4D-55DC-4BB9-AD97-DAD1339A7F87}";
    machine.Set(new(classKey, "AppID"), RawValue.Text(appId)); machine.Set(new(@"AppID\" + appId, "LocalService"), RawValue.Text("foreign-service"));
    Throws<RegistryConflictException>(() => Coordinator(machine).Register(false, true));
    Check(machine.Values.Count == 2);
});
Test("CurVer resolution and cycles are explicit", () =>
{
    var machine = new MemoryRegistry(); var user = new MemoryRegistry();
    machine.Set(new(@"Excel.Application\CurVer", ""), RawValue.Text("Excel.Application.16"));
    machine.Set(new(@"Excel.Application.16\CLSID", ""), RawValue.Text(RegistrationService.ExcelClsid));
    var resolver = new EffectiveRegistration(machine, user); Check(resolver.Resolve("Excel.Application").Clsid == RegistrationService.ExcelClsid);
    machine.Set(new(@"a\CurVer", ""), RawValue.Text("b")); machine.Set(new(@"b\CurVer", ""), RawValue.Text("a"));
    Throws<RegistryConflictException>(() => resolver.Resolve("a"));
});
Test("backup write and read-back integrity failures precede every registry mutation", () =>
{
    var machine = new MemoryRegistry();
    var path = Path.Combine(run, "unwritable-backup"); File.WriteAllText(path, "a file, not a directory");
    var repository = new FileBackupRepository(path, p => Directory.CreateDirectory(p), _ => { });
    Throws<IOException>(() => Coordinator(machine, repository: repository).Register(false, false)); Check(machine.Values.Count == 0);
    var directory = Path.Combine(run, "corrupted-backup");
    repository = new FileBackupRepository(directory, p => Directory.CreateDirectory(p), file => File.WriteAllText(file, "{broken"));
    Throws<InvalidDataException>(() => Coordinator(machine, repository: repository).Register(false, false)); Check(machine.Values.Count == 0);
    repository = new FileBackupRepository(Path.Combine(run, "acl-refused-backup"), p => Directory.CreateDirectory(p), _ => throw new UnauthorizedAccessException("test ACL rejection"));
    Throws<UnauthorizedAccessException>(() => Coordinator(machine, repository: repository).Register(false, false)); Check(machine.Values.Count == 0);
});
Test("audit failure before changes blocks install and audit failure afterwards rolls back", () =>
{
    var machine = new MemoryRegistry();
    Throws<IOException>(() => Coordinator(machine, audit: (_, _) => throw new IOException("Audit unavailable")).Register(false, false));
    Check(machine.Values.Count == 0);
    Throws<IOException>(() => Coordinator(machine, audit: (name, _) => { if (name == "Registry.After") throw new IOException("Audit unavailable"); }).Register(false, false));
    Check(machine.Values.Count == 0 && machine.Keys.Count == 0);
});
Test("separate resolution client failure rolls back the new installation", () =>
{
    var machine = new MemoryRegistry(); var verified = false;
    Throws<IOException>(() => Coordinator(machine).Register(false, false, () => { verified = true; throw new IOException("client failed"); }));
    Check(verified && machine.Values.Count == 0 && machine.Keys.Count == 0);
});
Test("unregister verifies installation identity and leaves foreign edits untouched", () =>
{
    var machine = new MemoryRegistry(); var directory = Path.Combine(run, "ownership-backups");
    var repository = new FileBackupRepository(directory, p => Directory.CreateDirectory(p), _ => { });
    var coordinator = Coordinator(machine, repository: repository); coordinator.Register(false, false);
    Throws<RegistryConflictException>(() => Coordinator(machine, repository: repository, exe: @"C:\different\o365ComWrapper.exe").Unregister(false));
    var server = new Address(@"CLSID\" + RegistrationService.DiagnosticClsid + @"\LocalServer32", "");
    machine.Set(server, RawValue.Text("someone else's update"));
    Throws<RegistryConflictException>(() => coordinator.Unregister(false)); Check(machine.Read(server) == RawValue.Text("someone else's update"));
});
Test("restore audit failure leaves the installed state intact", () =>
{
    var machine = new MemoryRegistry(); var directory = Path.Combine(run, "restore-audit-backups");
    var repository = new FileBackupRepository(directory, p => Directory.CreateDirectory(p), _ => { });
    var original = Coordinator(machine, repository: repository).Register(false, false);
    Throws<IOException>(() => Coordinator(machine, repository: repository, audit: (_, _) => throw new IOException("audit unavailable")).Restore(original.BackupId));
    Check(new RegistryTransaction(machine).IsInstalled(repository.Load(original.BackupId)));
});
Test("backup IDs, manifests and overwrite protection", () =>
{
    var machine = new MemoryRegistry(); var directory = Path.Combine(run, "manifest-backups");
    var repository = new FileBackupRepository(directory, p => Directory.CreateDirectory(p), _ => { });
    var outcome = Coordinator(machine, repository: repository).Register(false, false); var backup = repository.Load(outcome.BackupId);
    Throws<InvalidDataException>(() => repository.Load("../../unrelated"));
    Throws<IOException>(() => repository.SaveVerified(backup));
    Throws<InvalidDataException>(() => FileBackupRepository.Validate(backup with { AbsentKeys = [@"Unrelated\Office"] }, backup.Id));
    Throws<InvalidDataException>(() => FileBackupRepository.Validate(backup with { Machine = "someone else's machine" }, backup.Id));
});
Test("UAC argument boundaries, caller SID and canceled prompt", () =>
{
    var sid = Elevation.CurrentSid(); var args = new[] { "--restore", "path with spaces \\\" quotes" };
    var start = Elevation.Create(installationExe, args, sid);
    Check(start.UseShellExecute && start.Verb == "runas" && start.ArgumentList.Take(2).SequenceEqual(args));
    var forwarded = Elevation.ExtractCaller(start.ArgumentList.ToArray()); Check(forwarded.CallerSid == sid && forwarded.PublicArguments.SequenceEqual(args));
    Check(Elevation.Run(start, _ => throw new Win32Exception(1223)) == 3);
    Check(Elevation.Run(start, _ => 5) == 5);
    Throws<ArgumentException>(() => Elevation.ExtractCaller(["--status", Elevation.CallerOption, sid]));
    Throws<ArgumentException>(() => Elevation.ExtractCaller(["--restore", Elevation.CallerOption]));
    var otherProfile = new NativeRegistry(user: true, userSid: sid);
    Throws<InvalidOperationException>(() => otherProfile.Set(new("must-never-write", ""), RawValue.Text("no")));
    Throws<InvalidOperationException>(() => otherProfile.DeleteEmptyKey("must-never-delete"));
    Throws<InvalidOperationException>(() => NativeRegistry.CreateForIsolatedTests("not-a-guid"));
});
Test("installation offer requires explicit interactive consent and propagates install result", () =>
{
    using var output = new StringWriter(); var calls = 0;
    int Install() { calls++; return 5; }
    Check(InstallationOffer.Run(false, false, new StringReader("j"), output, Install) == 0 && calls == 0 && output.ToString() == "");
    Check(InstallationOffer.Run(true, true, new StringReader("j"), output, Install) == 0 && calls == 0);
    Check(InstallationOffer.Run(false, true, new StringReader(""), output, Install) == 0 && calls == 0);
    Check(InstallationOffer.Run(false, true, new StringReader("N"), output, Install) == 0 && calls == 0);
    Check(InstallationOffer.Run(false, true, new StringReader(" J "), output, Install) == 5 && calls == 1);
});
Test("ACL policy rejects writable product files and writable parents", () =>
{
    DirectorySecurity Descriptor(FileSystemRights userRights, bool userOwns = false)
    {
        var acl = new DirectorySecurity();
        acl.SetOwner(new SecurityIdentifier(userOwns ? WellKnownSidType.BuiltinUsersSid : WellKnownSidType.BuiltinAdministratorsSid, null));
        acl.AddAccessRule(new FileSystemAccessRule(new SecurityIdentifier(WellKnownSidType.BuiltinUsersSid, null), userRights, AccessControlType.Allow));
        return acl;
    }
    Security.ValidateDescriptor(Descriptor(FileSystemRights.ReadAndExecute), "test", true);
    Throws<UnauthorizedAccessException>(() => Security.ValidateDescriptor(Descriptor(FileSystemRights.Write), "test", true));
    Throws<UnauthorizedAccessException>(() => Security.ValidateDescriptor(Descriptor(FileSystemRights.DeleteSubdirectoriesAndFiles), "test parent", false));
    Throws<UnauthorizedAccessException>(() => Security.ValidateDescriptor(Descriptor(FileSystemRights.ReadAndExecute, true), "test", true));
    Security.ValidateDescriptor(Descriptor(FileSystemRights.CreateDirectories), "test parent", false);
});
Test("log fallback is readable and mandatory audit errors propagate", () =>
{
    var path = Path.Combine(run, "log-path-is-file"); File.WriteAllText(path, "not a directory");
    var original = Console.Error; using var errors = new StringWriter(); Console.SetError(errors);
    try
    {
        var logger = new Log(new LogSettings { Directory = path }); logger.Write("test");
        Throws<IOException>(() => logger.Write("audit", required: true));
    }
    finally { Console.SetError(original); }
    Check(errors.ToString().Contains("Logfehler"));
});
Test("Calc argument handoff to a real peer process keeps Unicode paths and user session", () =>
{
    var workbook = Converter.Convert(Source("a|b|\r\nx|y|\r\n"), Config()).OutputPath;
    var info = LibreOfficeLauncher.CreateStartInfo(workbook, Environment.ProcessPath!);
    Check(!info.UseShellExecute && info.ArgumentList.SequenceEqual(new[] { "--calc", workbook }));
    var logDirectory = Path.Combine(run, "calc-log");
    LibreOfficeLauncher.Open(workbook, new LibreOfficeSettings { ExecutablePath = Environment.ProcessPath! }, log: new Log(new LogSettings { Directory = logDirectory }));
    var receipt = workbook + ".receipt.json"; var deadline = Stopwatch.StartNew();
    while (!File.Exists(receipt) && deadline.ElapsedMilliseconds < 5000) Thread.Sleep(50);
    Check(File.Exists(receipt));
    using var data = JsonDocument.Parse(File.ReadAllText(receipt)); using var currentProcess = Process.GetCurrentProcess();
    Check(data.RootElement.GetProperty("arguments")[1].GetString() == workbook);
    Check(data.RootElement.GetProperty("sid").GetString() == Elevation.CurrentSid() && data.RootElement.GetProperty("session").GetInt32() == currentProcess.SessionId);
    Check(Directory.GetFiles(logDirectory, "*.jsonl").SelectMany(File.ReadLines).Any(l => l.Contains("Calc.Start")));
    Throws<InvalidDataException>(() => LibreOfficeLauncher.CreateStartInfo(workbook + ".tmp", Environment.ProcessPath!));
});
Test("missing Calc preserves the finished workbook and names its path", () =>
{
    var workbook = Converter.Convert(Source("a|b|\r\nx|y|\r\n"), Config()).OutputPath;
    try { LibreOfficeLauncher.Open(workbook, new LibreOfficeSettings(), _ => false); throw new Exception("Expected missing Calc"); }
    catch (FileNotFoundException ex) { Check(ex.Message.Contains(workbook) && File.Exists(workbook)); }
});
Test("progress window responds during a blocked caller and keeps errors until dismissed", () =>
{
    using var window = new ExportProgressWindow(new Log(new LogSettings { Directory = Path.Combine(run, "progress-logs") }));
    nint hwnd = 0;
    Check(SpinWait.SpinUntil(() => (hwnd = ComHostTestControl.ProgressWindow(Environment.ProcessId)) != 0, 5000), "Progress window missing");
    var label = ComHostTestControl.FindWindowEx(hwnd, 0, "STATIC", null);
    var bar = ComHostTestControl.FindWindowEx(hwnd, 0, "msctls_progress32", null);
    Check(ComHostTestControl.Text(label).Contains("vorbereitet"), "Initial status missing");
    window.Report(new("Excel-Datei erstellen …", 65));
    Check(SpinWait.SpinUntil(() => ComHostTestControl.Text(label).Contains("65 %"), 5000), "Window did not repaint while caller waited");
    Check(ComHostTestControl.SendMessage(bar, 0x0408, 0, 0) == 65, "Progress control position incorrect");
    window.Fail("Testfehler beim Schreiben");
    Check(SpinWait.SpinUntil(() => ComHostTestControl.Text(label).Contains("Testfehler"), 5000) && window.HasVisibleError);
    ComHostTestControl.Close(hwnd);
    Check(SpinWait.SpinUntil(() => window.IsClosed, 5000) && !window.HasVisibleError, "Error window did not close");
});
Test("conversion progress is monotonic and completes only after output is available", () =>
{
    var progress = new ProgressRecorder();
    var source = Source("a|b|\r\n" + string.Concat(Enumerable.Repeat("x|y|\r\n", 2000)));
    var result = Converter.Convert(source, Config(), progress);
    Check(progress.Events[0].Percent is null && progress.Events[^1].Percent == 100);
    var numbers = progress.Events.Where(p => p.Percent.HasValue).Select(p => p.Percent!.Value).ToArray();
    Check(numbers.All(p => p is >= 0 and <= 100) && numbers.SequenceEqual(numbers.Order()));
    Check(numbers.Any(p => p is > 45 and < 98) && File.Exists(result.OutputPath));
    Check(progress.Events.Count < 120, "Progress updates should be bounded by percentages");
    var failed = new ProgressRecorder();
    Throws<InvalidDataException>(() => Converter.Convert(Source("a|b|\r\nx|y|z|\r\n"), Config(), failed));
    Check(failed.Events.All(p => p.Percent != 100), "Failed import reported success");
});
Test("Refresh exporter honors General and Text without changing shared settings or source", () =>
{
    var config = Config(); var settings = new Settings { Conversion = config };
    var source = Source("Kennung|Betrag|Datum|Formel|\r\n00123|1.234,50|15.12.2026|=1+1|\r\n");
    var original = File.ReadAllBytes(source);
    var log = new Log(new LogSettings { Directory = Path.Combine(run, "refresh-model-logs") });
    var result = new TextRefreshExporter(settings, log).Export(new("TEXT;" + source, "A1", 1, "|", [2,1,1,2], true, true));
    using var document = SpreadsheetDocument.Open(result.OutputPath, false);
    Check(!new OpenXmlValidator().Validate(document).Any());
    var cells = Sheet(result.OutputPath).Descendants(ns + "c").ToDictionary(c => (string)c.Attribute("r")!);
    Check(cells["A2"].Value == "00123" && (string?)cells["A2"].Attribute("t") == "inlineStr");
    Check(cells["B2"].Element(ns + "v")!.Value == "1234.50" && (string?)cells["C2"].Attribute("s") == "3");
    Check(cells["D2"].Value == "=1+1" && !cells["D2"].Elements(ns + "f").Any());
    Check(config.AllColumnsAsText && config.ColumnTypes.Count == 0 && original.SequenceEqual(File.ReadAllBytes(source)));
});
Test("failed Refresh preserves exact source bytes and logs the backup path", () =>
{
    var directory = Path.Combine(run, "failed-input-logs");
    var log = new Log(new LogSettings { Directory = directory });
    var settings = new Settings { Conversion = Config() };
    var exporter = new TextRefreshExporter(settings, log);
    var source = Source("A|B|\r\n\"Text\"Rest|Wert|\r\n");
    var original = File.ReadAllBytes(source);
    var request = new TextRefreshRequest("TEXT;" + source, "A1", 1, "|", [], true, true);
    for (var i = 0; i < 2; i++)
        Throws<InvalidDataException>(() => exporter.Export(request));
    var backups = Directory.GetFiles(directory, "failed-input_*.html");
    Check(backups.Length == 2 && backups.All(p => File.ReadAllBytes(p).SequenceEqual(original)));
    Check(File.ReadAllBytes(source).SequenceEqual(original));
    var events = Directory.GetFiles(directory, "*.jsonl").SelectMany(File.ReadLines)
        .Select(line => JsonDocument.Parse(line).RootElement.Clone()).ToArray();
    Check(events.Count(e => e.GetProperty("event").GetString() == "Conversion.FailedInput.Saved") == 2);
    Check(backups.All(path => events.Any(e => e.GetProperty("event").GetString() == "Conversion.FailedInput.Saved" &&
        e.GetProperty("detail").GetProperty("backupPath").GetString() == path)));
    // The limit failure also retains the complete input, without truncation.
    settings.Conversion.MaxInputBytes = 2;
    Throws<InvalidDataException>(() => exporter.Export(request));
    Check(Directory.GetFiles(directory, "failed-input_*.html").Length == 3);
    settings.Conversion.MaxInputBytes = 52428800;
    exporter.Export(request with { Connection = "TEXT;" + Source("A|B|\r\nx|y|\r\n") });
    Check(Directory.GetFiles(directory, "failed-input_*.html").Length == 3, "Successful import created a backup");
    settings.Conversion.AllowedInputDirectory = Path.Combine(run, "forbidden");
    Throws<InvalidDataException>(() => exporter.Export(request));
    Check(Directory.GetFiles(directory, "failed-input_*.html").Length == 3, "Disallowed input was copied");
    File.SetLastWriteTimeUtc(backups[0], DateTime.UtcNow.AddDays(-15));
    log.Write("test.cleanup");
    Check(!File.Exists(backups[0]) && File.Exists(backups[1]), "Backup retention differs from log retention");
});
Test("backup write failure preserves the original conversion error", () =>
{
    var directory = Path.Combine(run, "blocked-log-directory");
    File.WriteAllText(directory, "not a directory");
    var source = Source("A|B|\r\n\"Text\"Rest|Wert|\r\n");
    try
    {
        Converter.Convert(source, Config(), log: new Log(new LogSettings { Directory = directory }));
        throw new Exception("Expected parse error");
    }
    catch (InvalidDataException ex) { Check(ex.Message.Contains("Zeile 2: Anführungszeichen nicht geschlossen.")); }
    Check(File.Exists(source));
});
Test("Refresh exporter rejects unsupported format and connections before writing", () =>
{
    var output = Path.Combine(run, "refresh-reject"); var settings = new Settings { Conversion = Config() }; settings.Conversion.OutputDirectory = output;
    var log = new Log(new LogSettings { Directory = Path.Combine(run, "refresh-reject-logs") });
    var exporter = new TextRefreshExporter(settings, log);
    var request = new TextRefreshRequest("TEXT;" + Source("a|b|\r\nx|y|\r\n"), "A1", 1, "|", [2,1], true, true);
    foreach (var invalid in new[] { request with { Connection = "URL;https://example.invalid/" }, request with { ParseType = 2 }, request with { Destination = "B2" }, request with { Delimiter = ";" }, request with { ColumnTypes = [9] } })
        Throws<NotSupportedException>(() => exporter.Export(invalid));
    Check(!Directory.Exists(output));
});
Test("Refresh exporter retains input path and encoding restrictions", () =>
{
    var settings = new Settings { Conversion = Config() }; settings.Conversion.AllowedInputDirectory = Path.Combine(run, "different-root");
    var log = new Log(new LogSettings { Directory = Path.Combine(run, "refresh-path-logs") });
    var exporter = new TextRefreshExporter(settings, log);
    var source = Source("a|b|\r\nx|y|\r\n");
    var request = new TextRefreshRequest("TEXT;" + source, "A1", 1, "|", [2,2], true, true);
    Throws<InvalidDataException>(() => exporter.Export(request));
    settings.Conversion.AllowedInputDirectory = run;
    File.WriteAllText(source, "a|b|", Encoding.UTF8);
    Throws<InvalidDataException>(() => exporter.Export(request));
});
Test("native TEXT Refresh exports 39 columns and opens Calc once in caller session", () =>
{
    var directory = Path.Combine(run, "com-refresh"); Directory.CreateDirectory(directory);
    var source = Path.Combine(directory, "Arbeitsaufträge Ä.html");
    var header = string.Join('|', Enumerable.Range(1,39).Select(i => "Spalte " + i));
    var cells = Enumerable.Repeat("Wert",39).ToArray(); cells[0] = "00123"; cells[1] = "1.234,50"; cells[2] = "=1+1";
    File.WriteAllText(source, header + "|\r\n" + string.Join('|', cells) + "|\r\n", new UnicodeEncoding(false,true,true));
    var before = File.ReadAllBytes(source);
    Process Start(string argument)
    {
        var start = new ProcessStartInfo(Environment.ProcessPath!) { ArgumentList = { argument }, UseShellExecute = false, RedirectStandardOutput = true, RedirectStandardError = true, CreateNoWindow = true };
        start.Environment["O365COMWRAPPER_TEST_LOG_DIRECTORY"] = Path.Combine(directory,"logs");
        start.Environment["O365COMWRAPPER_TEST_REFRESH_INPUT"] = source;
        return Process.Start(start)!;
    }
    using var server = Start("--com-server-export");
    try
    {
        var ready = server.StandardOutput.ReadLineAsync(); Check(ready.Wait(10000) && ready.Result!.Contains("bereit"));
        using var client = Start("--com-client-export"); Check(client.WaitForExit(30000), "Refresh client timeout");
        Check(client.ExitCode == 0, client.StandardOutput.ReadToEnd() + client.StandardError.ReadToEnd());
        nint errorWindow = 0;
        Check(SpinWait.SpinUntil(() =>
        {
            errorWindow = ComHostTestControl.ProgressWindow(server.Id);
            var label = ComHostTestControl.FindWindowEx(errorWindow, 0, "STATIC", null);
            return errorWindow != 0 && ComHostTestControl.Text(label).Contains("nicht abgeschlossen");
        }, 5000), "Refresh error must remain visible after COM Quit/release");
        ComHostTestControl.Close(errorWindow);
        Check(server.WaitForExit(10000) && server.ExitCode == 0, "Refresh host shutdown failed");
        var output = Directory.GetFiles(Path.Combine(directory,"exports"),"*.xlsx").Single();
        var deadline = Stopwatch.StartNew(); while (!File.Exists(output + ".receipt.json") && deadline.ElapsedMilliseconds < 5000) Thread.Sleep(50);
        using var receipt = JsonDocument.Parse(File.ReadAllText(output + ".receipt.json"));
        using var process = Process.GetCurrentProcess();
        Check(receipt.RootElement.GetProperty("sid").GetString() == Elevation.CurrentSid() && receipt.RootElement.GetProperty("session").GetInt32() == process.SessionId);
        Check(receipt.RootElement.GetProperty("elevated").GetBoolean() == Security.IsAdministrator(), "Calc peer changed elevation state");
        var sheet = Sheet(output); Check(sheet.Descendants(ns + "row").Count() == 2 && sheet.Descendants(ns + "c").Count() == 78);
        var values = sheet.Descendants(ns + "c").ToDictionary(c => (string)c.Attribute("r")!);
        Check(values["A2"].Value == "00123" && values["B2"].Element(ns + "v")!.Value == "1234.50" && values["C2"].Value == "=1+1");
        Check(before.SequenceEqual(File.ReadAllBytes(source)));
        var events = Directory.GetFiles(Path.Combine(directory,"logs"),"*.jsonl").SelectMany(File.ReadLines).Select(s => JsonDocument.Parse(s).RootElement.Clone()).ToArray();
        Check(events.Count(e => e.GetProperty("event").GetString() == "Calc.Start") == 1);
        var calc = events.Single(e => e.GetProperty("event").GetString() == "Calc.Start").GetProperty("detail");
        Check(calc.GetProperty("elevated").GetBoolean() == Security.IsAdministrator() && calc.GetProperty("session").GetInt32() == process.SessionId && calc.GetProperty("userSid").GetString() == Elevation.CurrentSid());
        Check(events.Count(e => e.GetProperty("event").GetString() == "COM.Refresh.Complete") == 1);
        Check(events.Any(e => e.GetProperty("event").GetString() == "COM.QueryTable.Refresh.Failed"));
    }
    finally { if (!server.HasExited) { server.Kill(); server.WaitForExit(); } }
});
Test("cross process native COM activation and IDispatch without registry writes", () =>
{
    var directory = Path.Combine(run, "com-normal");
    Process Start(string argument) => StartComPeer(argument, directory);
    using var server = Start("--com-server");
    try
    {
        var ready = server.StandardOutput.ReadLineAsync();
        Check(ready.Wait(10000) && ready.Result?.Contains("bereit") == true, "COM server not ready");
        using var client = Start("--com-client"); Check(client.WaitForExit(90000), "COM client timeout");
        var output = client.StandardOutput.ReadToEnd() + client.StandardError.ReadToEnd(); Check(client.ExitCode == 0, output); Console.WriteLine(output.Trim());
        Check(output.Contains("VT_DISPATCH"), "Application property was not verified");
        Check(output.Contains("Version: VT_BSTR, wrapper=" + ProductInfo.Version), "Version property was not verified");
        Check(output.Contains("Visible: VT_BOOL get/put"), "Visible property was not verified");
        Check(output.Contains("Workbooks/Quit:"), "Workbooks and Quit were not verified");
        Check(output.Contains("Workbooks.Add:"), "Workbooks.Add was not verified");
        Check(output.Contains("ActiveSheet:"), "ActiveSheet was not verified");
        Check(output.Contains("ProtectContents:"), "ProtectContents was not verified");
        Check(output.Contains("Range:"), "Range was not verified");
        Check(output.Contains("Range.Select:"), "Range.Select was not verified");
        Check(output.Contains("QueryTables:"), "QueryTables was not verified");
        Check(output.Contains("QueryTables.Add:"), "QueryTables.Add was not verified");
        Check(output.Contains("QueryTable.Name:"), "QueryTable.Name was not verified");
        Check(output.Contains("QueryTable.FieldNames:"), "QueryTable.FieldNames was not verified");
        Check(output.Contains("QueryTable.RowNumbers:"), "QueryTable.RowNumbers was not verified");
        Check(output.Contains("QueryTable.FillAdjacentFormulas:"), "QueryTable.FillAdjacentFormulas was not verified");
        Check(output.Contains("QueryTable.PreserveFormatting:"), "QueryTable.PreserveFormatting was not verified");
        Check(output.Contains("QueryTable.RefreshOnFileOpen:"), "QueryTable.RefreshOnFileOpen was not verified");
        Check(output.Contains("QueryTable.RefreshStyle:"), "QueryTable.RefreshStyle was not verified");
        Check(output.Contains("QueryTable.TextFileParseType:"), "QueryTable.TextFileParseType was not verified");
        Check(output.Contains("QueryTable.TextImportOptions: 18"), "Text import option bundle was not verified");
        Check(output.Contains("QueryTable.RefreshPeriod:"), "QueryTable.RefreshPeriod was not verified");
        Check(output.Contains("QueryTable.SavePassword:"), "QueryTable.SavePassword was not verified");
        Check(output.Contains("QueryTable.SaveData:"), "QueryTable.SaveData was not verified");
        Check(output.Contains("QueryTable.AdjustColumnWidth:"), "QueryTable.AdjustColumnWidth was not verified");
        Check(server.WaitForExit(10000), "COM server lifetime timeout"); Check(server.ExitCode == 0, server.StandardError.ReadToEnd());
        var logs = Directory.EnumerateFiles(directory, $"*_{server.Id}_*.jsonl").SelectMany(File.ReadLines).ToArray();
        Check(logs.Any(l => l.Contains("COM.QueryInterface")) && logs.Any(l => l.Contains("COM.GetIDsOfNames")) && logs.Any(l => l.Contains("COM.Invoke")));
        Check(logs.Any(l => l.Contains("COM.Range") && l.Contains("B2:D4")), "Normalized range address missing from diagnostic log");
        Check(logs.Any(l => l.Contains("COM.Range.Select")), "Range selection missing from diagnostic log");
        Check(logs.Any(l => l.Contains("COM.QueryTables")), "QueryTables object missing from diagnostic log");
        Check(logs.Any(l => l.Contains("COM.QueryTable.Name")) && !logs.Any(l => l.Contains("DiagQueryName_")), "QueryTable.Name events missing or raw name leaked without opt-in");
        using var typed = JsonDocument.Parse(logs.Single(l => l.Contains("\"dispid\":987655")));
        var detail = typed.RootElement.GetProperty("detail");
        Check(detail.GetProperty("types").EnumerateArray().Select(v => v.GetInt32()).SequenceEqual(new[] { 8, 8204, 10, 0 }));
        Check(detail.GetProperty("named")[0].GetInt32() == -3 && detail.GetProperty("flags").GetInt32() == 4);
        Check(detail.GetProperty("values").ValueKind == JsonValueKind.Null);
        using var shutdown = JsonDocument.Parse(logs.Single(l => l.Contains("COM.Shutdown")));
        Check(shutdown.RootElement.GetProperty("detail").GetProperty("reason").GetString() == "IdleTimeout");
        Check(shutdown.RootElement.GetProperty("detail").GetProperty("createRequests").GetInt32() >= 1);
    }
    finally { if (!server.HasExited) { server.Kill(); server.WaitForExit(); } }
});
Test("manual elevated diagnostic profile accepts probe and records explicit mode", () =>
{
    var directory = Path.Combine(run, "com-manual");
    Process Start(string argument) => StartComPeer(argument, directory);
    using var server = Start("--com-server-adminopt");
    try
    {
        var ready = server.StandardOutput.ReadLineAsync();
        Check(ready.Wait(10000) && ready.Result?.Contains("bereit") == true, "Manual diagnostic server not ready");
        using var client = Start("--com-client");
        Check(client.WaitForExit(90000) && client.ExitCode == 0, "Manual diagnostic probe failed");
        Check(server.WaitForExit(10000) && server.ExitCode == 0, "Manual diagnostic shutdown failed");
        var activation = Directory.EnumerateFiles(directory, $"*_{server.Id}_*.jsonl").SelectMany(File.ReadLines).Single(l => l.Contains("COM.Activation"));
        using var data = JsonDocument.Parse(activation);
        Check(data.RootElement.GetProperty("detail").GetProperty("mode").GetString() == "ElevatedDiagnostics");
        Check(data.RootElement.GetProperty("detail").GetProperty("diagnosticOnly").GetBoolean());
    }
    finally { if (!server.HasExited) { server.Kill(); server.WaitForExit(); } }
});
Test("manual version override returns 16.0 across processes and logs the diagnostic choice", () =>
{
    var directory = Path.Combine(run, "com-version");
    using var server = StartComPeer("--com-server-version", directory);
    try
    {
        var ready = server.StandardOutput.ReadLineAsync();
        Check(ready.Wait(10000) && ready.Result?.Contains("bereit") == true, "Version host not ready");
        using var client = StartComPeer("--com-client-version", directory);
        Check(client.WaitForExit(90000), "Version client timeout");
        var output = client.StandardOutput.ReadToEnd() + client.StandardError.ReadToEnd();
        Check(client.ExitCode == 0 && output.Contains("reported=16.0"), output);
        Check(server.WaitForExit(10000) && server.ExitCode == 0, "Version host shutdown failed");
        var lines = Directory.GetFiles(directory, $"*_{server.Id}_*.jsonl").SelectMany(File.ReadLines).ToArray();
        using var activation = JsonDocument.Parse(lines.Single(l => l.Contains("COM.Activation")));
        var detail = activation.RootElement.GetProperty("detail");
        Check(detail.GetProperty("versionOverride").GetBoolean() && detail.GetProperty("reportedVersion").GetString() == "16.0");
        Check(lines.Any(l => l.Contains("COM.Shutdown")));
    }
    finally { if (!server.HasExited) { server.Kill(); server.WaitForExit(); } }
});
Test("manual default window logs explicit quit and zero client requests", () =>
{
    var directory = Path.Combine(run, "com-empty");
    using var server = StartComPeer("--com-server-default-quit", directory);
    try
    {
        var ready = server.StandardOutput.ReadLineAsync();
        Check(ready.Wait(10000) && ready.Result?.Contains("600s") == true, "Manual diagnostic default is not ten minutes");
        Check(server.WaitForExit(10000) && server.ExitCode == 0, "Explicit message-loop quit failed");
        var lines = Directory.EnumerateFiles(directory, $"*_{server.Id}_*.jsonl").SelectMany(File.ReadLines).ToArray();
        using var shutdown = JsonDocument.Parse(lines.Single(l => l.Contains("COM.Shutdown")));
        var detail = shutdown.RootElement.GetProperty("detail");
        Check(detail.GetProperty("reason").GetString() == "MessageLoopQuit" && detail.GetProperty("createRequests").GetInt32() == 0);
        Check(detail.GetProperty("nameRequests").GetInt32() == 0 && detail.GetProperty("invokeRequests").GetInt32() == 0);
        Check(Array.FindIndex(lines, l => l.Contains("COM.Stopping")) < Array.FindIndex(lines, l => l.Contains("COM.Shutdown")));
    }
    finally { if (!server.HasExited) { server.Kill(); server.WaitForExit(); } }
});
Console.WriteLine($"RESULT: {passed} passed, {failures} failed. No persistent COM registry changes performed.");
return failures == 0 ? 0 : 1;
}
}

sealed class MemoryRegistry : IRegistryStore
{
    public Dictionary<Address, RawValue> Values { get; } = [];
    public HashSet<string> Keys { get; } = new(StringComparer.OrdinalIgnoreCase);
    public int FailSetNumber { get; set; }
    public bool FailRollback { get; set; }
    private int sets;
    public bool KeyExists(string key) => Keys.Contains(key);
    public RawValue? Read(Address address) => Values.GetValueOrDefault(address);
    public void Set(Address address, RawValue? value)
    {
        if (++sets == FailSetNumber || (FailRollback && sets > FailSetNumber)) throw new IOException("Injected registry failure");
        if (value is null) { Values.Remove(address); return; }
        Values[address] = value;
        for (var key = address.Key; ; key = key[..key.LastIndexOf('\\')]) { Keys.Add(key); if (!key.Contains('\\')) break; }
    }
    public void DeleteEmptyKey(string key)
    {
        if (Values.Keys.Any(a => a.Key == key) || Keys.Any(k => k.StartsWith(key + "\\", StringComparison.OrdinalIgnoreCase))) throw new IOException("Not empty");
        Keys.Remove(key);
    }
}
