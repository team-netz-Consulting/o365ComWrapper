using System.Text;

namespace O365ComWrapper.Conversion;

public sealed record DataRow(int Line, string[] Cells, bool TrailingDelimiter);

public static class DelimitedParser
{
    // Strict RFC-style quoting, with the EMS pipe delimiter. Records are streamed.
    public static IEnumerable<DataRow> Read(TextReader reader)
    {
        var cells = new List<string>();
        var field = new StringBuilder();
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
                    if (reader.Peek() == '"') { reader.Read(); field.Append('"'); }
                    else { quoted = false; closed = true; }
                }
                else
                {
                    field.Append(c);
                    if (c == '\n' || (c == '\r' && reader.Peek() != '\n')) line++;
                }
                if (field.Length > 32767) throw new InvalidDataException($"Zeile {line}: Excel-Zelllimit überschritten.");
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
                }
                else field.Append(c);
                trailing = false;
            }
            if (field.Length > 32767 || cells.Count > 16384)
                throw new InvalidDataException($"Zeile {line}: Excel-Zell-/Spaltenlimit überschritten.");
        }
    }
}
