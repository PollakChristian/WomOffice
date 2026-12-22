using System.Globalization;
using System.Text;
using ClosedXML.Excel;

namespace WomOffice.Tabelle;

/// <summary>CSV wie im deutschen Excel: Semikolon als Trenner, Komma als Dezimalzeichen.</summary>
public static class CsvIo
{
    static readonly CultureInfo De = new("de-DE");

    /// <summary>Sieht aus wie eine Zahl, würde als Zahl aber verändert: führende Null, mehr als 15 Ziffern, „3E8“.</summary>
    static readonly System.Text.RegularExpressions.Regex NurText = new(@"^\s*[+-]?(0\d+|\d{16,}|\d+[eE][+-]?\d+)\s*$");

    public static XLWorkbook Load(string file)
    {
        var bytes = File.ReadAllBytes(file);
        string text;
        // UTF-8 (mit oder ohne BOM), sonst Windows-Zeichensatz (ältere Bank-Exporte)
        try { text = new UTF8Encoding(false, true).GetString(bytes); }
        catch (DecoderFallbackException) { text = Encoding.GetEncoding(1252).GetString(bytes); }
        text = text.TrimStart('\ufeff');

        var firstLine = text.Split('\n').FirstOrDefault() ?? "";
        var sep = new[] { ';', '\t', ',' }.OrderByDescending(c => firstLine.Count(x => x == c)).First();

        var wb = new XLWorkbook();
        var name = Path.GetFileNameWithoutExtension(file);
        foreach (var ch in new[] { ':', '\\', '/', '?', '*', '[', ']' }) name = name.Replace(ch, '_');
        var ws = wb.AddWorksheet(string.IsNullOrWhiteSpace(name) ? "Tabelle1" : (name.Length > 31 ? name[..31] : name));
        var r = 1;
        foreach (var row in Parse(text, sep))
        {
            for (var c = 0; c < row.Count; c++)
            {
                var v = row[c];
                if (v.Length == 0) continue;
                var cell = ws.Cell(r, c + 1);
                if (NurText.IsMatch(v))
                    cell.SetValue(v); // PLZ, Telefon-, Konto- und Artikelnummern unverändert lassen
                else if (sep == ',' && CellText.TryNumber(v, out _) == false && double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out var inv))
                    cell.Value = inv; // englische CSV
                else if (v.StartsWith('='))
                    cell.Value = v;   // Formeln aus CSV nicht ausführen
                else
                    CellText.Apply(cell, v);
            }
            r++;
        }
        try { ws.Columns(1, Math.Max(1, ws.LastColumnUsed()?.ColumnNumber() ?? 1)).AdjustToContents(1, 200, 8, 60); } catch { }
        return wb;
    }

    static IEnumerable<List<string>> Parse(string text, char sep)
    {
        var row = new List<string>();
        var sb = new StringBuilder();
        var q = false;
        for (var i = 0; i < text.Length; i++)
        {
            var ch = text[i];
            if (q)
            {
                if (ch == '"' && i + 1 < text.Length && text[i + 1] == '"') { sb.Append('"'); i++; }
                else if (ch == '"') q = false;
                else sb.Append(ch);
                continue;
            }
            if (ch == '"') { q = true; continue; }
            if (ch == sep) { row.Add(sb.ToString()); sb.Clear(); continue; }
            if (ch == '\r') continue;
            if (ch == '\n') { row.Add(sb.ToString()); sb.Clear(); yield return row; row = new List<string>(); continue; }
            sb.Append(ch);
        }
        if (sb.Length > 0 || row.Count > 0) { row.Add(sb.ToString()); yield return row; }
    }

    public static void Save(IXLWorksheet ws, string file)
    {
        var sb = new StringBuilder();
        var used = ws.RangeUsed();
        if (used != null)
        {
            var lastRow = used.LastRow().RowNumber();
            var lastCol = used.LastColumn().ColumnNumber();
            for (var r = 1; r <= lastRow; r++)
            {
                for (var c = 1; c <= lastCol; c++)
                {
                    if (c > 1) sb.Append(';');
                    var cell = ws.Cell(r, c);
                    var v = cell.Value;
                    string s = v.Type switch
                    {
                        XLDataType.Number => v.GetNumber().ToString("0.###############", De),
                        XLDataType.DateTime => CellText.Display(cell, out _),
                        _ => CellText.Display(cell, out _)
                    };
                    if (s.Contains(';') || s.Contains('"') || s.Contains('\n')) s = "\"" + s.Replace("\"", "\"\"") + "\"";
                    sb.Append(s);
                }
                sb.Append("\r\n");
            }
        }
        File.WriteAllText(file, sb.ToString(), new UTF8Encoding(true));
    }
}
