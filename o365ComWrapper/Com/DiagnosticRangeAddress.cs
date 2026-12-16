using System.Globalization;
using System.Text.RegularExpressions;

namespace O365ComWrapper.Com;

// Bounded diagnostic subset: rectangular A1 references, complete rows and complete columns.
public sealed record DiagnosticRangeAddress(int FirstRow, int FirstColumn, int LastRow, int LastColumn)
{
    public const int MaxRow = 1048576, MaxColumn = 16384;
    private static readonly Regex Endpoint = new(@"^\$?([A-Z]{1,3})?\$?([1-9][0-9]{0,6})?$", RegexOptions.CultureInvariant | RegexOptions.IgnoreCase | RegexOptions.NonBacktracking);
    public static DiagnosticRangeAddress Parse(string cell1, string? cell2 = null)
    {
        var first = ParseArea(cell1);
        if (cell2 is null) return first;
        var second = ParseArea(cell2);
        return new(Math.Min(first.FirstRow, second.FirstRow), Math.Min(first.FirstColumn, second.FirstColumn), Math.Max(first.LastRow, second.LastRow), Math.Max(first.LastColumn, second.LastColumn));
    }
    private static DiagnosticRangeAddress ParseArea(string value)
    {
        if (string.IsNullOrWhiteSpace(value) || value.Length > 64) throw new ArgumentException("Ungültige Diagnose-A1-Adresse.");
        var parts = value.Trim().Split(':');
        if (parts.Length is < 1 or > 2) throw new ArgumentException("Nur rechteckige A1-Adressen sind implementiert.");
        (int Row, int Column) Read(string text)
        {
            var match = Endpoint.Match(text);
            if (!match.Success || text.Length == 0) throw new ArgumentException("Ungültiger A1-Endpunkt.");
            var column = 0;
            foreach (var letter in match.Groups[1].Value.ToUpperInvariant()) column = column * 26 + letter - 'A' + 1;
            var row = match.Groups[2].Success ? int.Parse(match.Groups[2].Value, CultureInfo.InvariantCulture) : 0;
            if (column > MaxColumn || row > MaxRow || column == 0 && row == 0) throw new ArgumentException("A1-Adresse außerhalb des Blattbereichs.");
            return (row, column);
        }
        var a = Read(parts[0]); var b = parts.Length == 1 ? a : Read(parts[1]);
        if ((a.Row == 0) != (b.Row == 0) || (a.Column == 0) != (b.Column == 0) || parts.Length == 1 && (a.Row == 0 || a.Column == 0))
            throw new ArgumentException("Unvollständige oder gemischte A1-Adresse.");
        return new(a.Row == 0 ? 1 : Math.Min(a.Row, b.Row), a.Column == 0 ? 1 : Math.Min(a.Column, b.Column),
            a.Row == 0 ? MaxRow : Math.Max(a.Row, b.Row), a.Column == 0 ? MaxColumn : Math.Max(a.Column, b.Column));
    }
    public override string ToString()
    {
        static string Column(int value)
        {
            var name = "";
            while (value > 0) { value--; name = (char)('A' + value % 26) + name; value /= 26; }
            return name;
        }
        var first = Column(FirstColumn) + FirstRow.ToString(CultureInfo.InvariantCulture);
        var last = Column(LastColumn) + LastRow.ToString(CultureInfo.InvariantCulture);
        return first == last ? first : first + ":" + last;
    }
}
