using System.Diagnostics;
using System.Text.Json;

namespace O365ComWrapper;

public sealed class Log
{
    private readonly LogSettings settings;
    private readonly string directory;
    private readonly string correlation = Guid.NewGuid().ToString("N");
    private int sequence;
    private readonly object gate = new();
    public Log(LogSettings settings, bool administrative = false)
    {
        this.settings = settings;
        directory = administrative ? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData), "o365ComWrapper", "Logs") : Settings.Resolve(settings.Directory);
    }
    public void Write(string name, object? detail = null, bool required = false)
    {
        try
        {
            lock (gate)
            {
                Directory.CreateDirectory(directory);
                if (required) Registry.Security.RequireProtected(directory);
                foreach (var old in Directory.EnumerateFiles(directory, "*.jsonl"))
                {
                    try { if (File.GetLastWriteTimeUtc(old) < DateTime.UtcNow.AddDays(-settings.RetentionDays)) File.Delete(old); }
                    catch (IOException) { }
                    catch (UnauthorizedAccessException) { }
                }
                using var process = Process.GetCurrentProcess();
                string Serialize(object? data) => JsonSerializer.Serialize(new { timestamp = DateTimeOffset.Now, version = ProductInfo.Version, pid = Environment.ProcessId, session = process.SessionId, correlation, @event = name, detail = data });
                var line = Serialize(detail);
                var limit = settings.MaxFileSizeMB * 1024L * 1024;
                var bytes = System.Text.Encoding.UTF8.GetByteCount(line) + 2;
                if (bytes > limit)
                {
                    if (required) throw new IOException("Auditereignis überschreitet das Loglimit.");
                    line = Serialize(new { result = "Details wegen Größenlimit ausgelassen", originalBytes = bytes });
                    bytes = System.Text.Encoding.UTF8.GetByteCount(line) + 2;
                }
                var path = Path.Combine(directory, $"{DateTime.UtcNow:yyyyMMdd}_{Environment.ProcessId}_{correlation}_{sequence}.jsonl");
                if (File.Exists(path) && new FileInfo(path).Length + bytes > limit) { sequence++; path = Path.Combine(directory, $"{DateTime.UtcNow:yyyyMMdd}_{Environment.ProcessId}_{correlation}_{sequence}.jsonl"); }
                using var stream = new FileStream(path, FileMode.Append, FileAccess.Write, FileShare.Read);
                using var writer = new StreamWriter(stream);
                writer.WriteLine(line); writer.Flush();
                if (required) stream.Flush(true);
            }
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Logfehler ({name}): {ex.Message}");
            if (required) throw new IOException("Administratives Audit nicht verfügbar; Vorgang abgebrochen.", ex);
        }
    }
}
