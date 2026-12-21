using System.Text;

namespace O365ComWrapper.Conversion;

public sealed record DataRow(int Line, string[] Cells, bool TrailingDelimiter);

public static class DelimitedParser
{
    // Strict RFC-style quoting by default. EMS also emits unescaped quotes inside quoted fields.
    public static IEnumerable<DataRow> Read(TextReader reader, bool allowUnescapedQuotes = false)
    {
        var cells = new List<string>();
        var field = new StringBuilder();
        var rawField = new StringBuilder();
        var rawQuotes = false;
        var line = 1;
        var start = 1;
        var quoted = false;
        var closed = false;
        var any = false;
        var trailing = false;
        while (true)
        {
            var n = reader.Read();
            if (n < 0)
            {
                if (quoted) throw new InvalidDataException($"Zeile {start}: Anführungszeichen nicht geschlossen.");
                if (any) { cells.Add(field.ToString()); yield return new(start, cells.ToArray(), trailing); }
                yield break;
            }
            var c = (char)n;
            any = true;
            if (quoted)
            {
                if (c == '"')
                {
                    var next = reader.Peek();
                    if (allowUnescapedQuotes && next is not (-1 or '|' or '\r' or '\n') && (rawQuotes || next != '"'))
                    {
                        rawQuotes = true; rawField.Append(c);
                    }
                    else if (!rawQuotes && next == '"')
                    {
                        reader.Read(); field.Append('"');
                        if (allowUnescapedQuotes) rawField.Append("\"\"");
                    }
                    else
                    {
                        quoted = false; closed = true;
                        if (rawQuotes) { field.Clear(); field.Append(rawField); }
                    }
                }
                else
                {
                    field.Append(c);
                    if (allowUnescapedQuotes) rawField.Append(c);
                    if (c == '\n' || (c == '\r' && reader.Peek() != '\n')) line++;
                }
                if (field.Length > 32767 || rawQuotes && rawField.Length > 32767)
                    throw new InvalidDataException($"Zeile {line}: Excel-Zelllimit überschritten.");
                continue;
            }
            if (c == '|')
            {
                cells.Add(field.ToString()); field.Clear(); closed = false; trailing = true;
            }
            else if (c is '\r' or '\n')
            {
                if (c == '\r' && reader.Peek() == '\n') reader.Read();
                cells.Add(field.ToString());
                yield return new(start, cells.ToArray(), trailing);
                cells.Clear(); field.Clear(); closed = false; trailing = false; any = false;
                start = ++line;
            }
            else
            {
                if (closed) throw new InvalidDataException($"Zeile {line}: Zeichen nach schließendem Anführungszeichen.");
                if (c == '"')
                {
                    if (field.Length != 0) throw new InvalidDataException($"Zeile {line}: Anführungszeichen mitten im Feld.");
                    quoted = true;
                    rawField.Clear(); rawQuotes = false;
                }
                else field.Append(c);
                trailing = false;
            }
            if (field.Length > 32767 || cells.Count > 16384)
                throw new InvalidDataException($"Zeile {line}: Excel-Zell-/Spaltenlimit überschritten.");
        }
    }
}
