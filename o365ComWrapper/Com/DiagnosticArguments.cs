using System.Globalization;

namespace O365ComWrapper.Com;

public static class DiagnosticArguments
{
    public const string IdleOption = "--idle-timeout-seconds";
    public const string ExcelVersionOption = "--diagnostic-excel-version";
    public static (string[] Arguments, string? ExcelVersion) ExtractExcelVersion(string[] arguments)
    {
        var index = Array.IndexOf(arguments, ExcelVersionOption);
        if (index < 0) return (arguments, null);
        if (arguments[0] != "--diagnose" || !arguments.Contains("--excel") || index + 1 >= arguments.Length
            || Array.LastIndexOf(arguments, ExcelVersionOption) != index || arguments[index + 1] != "16.0")
            throw new ArgumentException("--diagnostic-excel-version 16.0 ist nur bei --diagnose --excel zulässig.");
        return (arguments.Where((_, position) => position != index && position != index + 1).ToArray(), "16.0");
    }
    public static (string[] Arguments, int? IdleSeconds) Extract(string[] arguments)
    {
        var index = Array.IndexOf(arguments, IdleOption);
        if (index < 0) return (arguments, null);
        if (arguments[0] != "--diagnose" || index + 1 >= arguments.Length || Array.LastIndexOf(arguments, IdleOption) != index
            || !int.TryParse(arguments[index + 1], NumberStyles.None, CultureInfo.InvariantCulture, out var seconds) || seconds is < 1 or > 3600)
            throw new ArgumentException("--idle-timeout-seconds ist nur bei --diagnose mit 1 bis 3600 Sekunden zulässig.");
        return (arguments.Where((_, position) => position != index && position != index + 1).ToArray(), seconds);
    }
    public static int DefaultIdleSeconds(ComHostMode mode) => mode switch
    {
        ComHostMode.Activation => 30,
        ComHostMode.Diagnostics or ComHostMode.ElevatedDiagnostics => 600,
        _ => throw new ArgumentOutOfRangeException(nameof(mode))
    };
}
