using System.Globalization;
using System.Text.RegularExpressions;
using ClosedXML.Excel;

namespace WomOffice.Tabelle;

/// <summary>Erkennt, was in eine Zelle getippt wurde, und liefert den Anzeigetext einer Zelle.</summary>
public static class CellText
{
    static readonly CultureInfo De = new("de-DE");

    public const string FmtZahl = "#,##0.00";
    public const string FmtWaehrung = "#,##0.00 \"€\"";
    public const string FmtProzent = "0%";
    public const string FmtDatum = "dd.mm.yyyy";
    public const string FmtZeit = "hh:mm";

    /// <summary>Schreibt die Eingabe in die Zelle (Zahl, Datum, Formel, Text …).</summary>
    public static void Apply(IXLCell cell, string input)
    {
        if (string.IsNullOrEmpty(input))
        {
            cell.Clear(XLClearOptions.Contents);
            return;
        }
        if (input.StartsWith('=') && input.Length > 1)
        {
            cell.FormulaA1 = FormulaLang.ToFile(input[1..]);
            AutoFormatFormula(cell);
            return;
        }
        if (input.StartsWith('\''))
        {
            cell.SetValue(input[1..]);
            if (cell.Style.NumberFormat.Format != "@") { } // Text bleibt Text
            return;
        }

        var (value, fmt) = Parse(input, cell.Style.NumberFormat.Format ?? "");
        cell.Value = value;
        if (fmt != null) cell.Style.NumberFormat.Format = fmt;
    }

    static readonly Regex Waehrung = new(@"^\s*(-?)\s*(?:€\s*)?(-?[\d.]*\d(?:,\d+)?)\s*(?:€|EUR|Euro)?\s*$", RegexOptions.IgnoreCase);

    public static (XLCellValue Value, string? Format) Parse(string input, string currentFormat)
    {
        var s = input.Trim();
        if (currentFormat == "@") return (input, null);

        // Prozent: 19%  /  19,5 %
        if (s.EndsWith('%') && TryNumber(s[..^1], out var p))
            return (p / 100, currentFormat.Contains('%') ? null : (s.Contains(',') ? "0.0%" : FmtProzent));

        // Währung: 12,50 €  /  € 12,50  /  12 EUR
        if (s.Contains('€') || s.EndsWith("EUR", StringComparison.OrdinalIgnoreCase) || s.EndsWith("Euro", StringComparison.OrdinalIgnoreCase))
        {
            var m = Waehrung.Match(s);
            if (m.Success && TryNumber(m.Groups[2].Value, out var eur))
                return (m.Groups[1].Value == "-" ? -eur : eur, currentFormat.Contains('€') ? null : FmtWaehrung);
        }

        if (TryNumber(s, out var n))
            return (n, s.Contains('.') && (currentFormat is "" or "General") ? (s.Contains(',') ? FmtZahl : "#,##0") : null);

        // Datum: 24.12.2026 / 24.12.26 / 24.12.
        var dm = Regex.Match(s, @"^(\d{1,2})\.(\d{1,2})\.(\d{2,4})?$");
        if (dm.Success)
        {
            var d = int.Parse(dm.Groups[1].Value);
            var mo = int.Parse(dm.Groups[2].Value);
            var y = dm.Groups[3].Success ? int.Parse(dm.Groups[3].Value) : DateTime.Today.Year;
            if (y < 100) y += y < 70 ? 2000 : 1900;
            if (mo is >= 1 and <= 12 && d >= 1 && d <= DateTime.DaysInMonth(y, mo))
                return (new DateTime(y, mo, d), IsDateFormat(currentFormat) ? null : FmtDatum);
        }
        // Uhrzeit: 8:30 / 14:05
        var tm = Regex.Match(s, @"^(\d{1,2}):(\d{2})(?::(\d{2}))?$");
        if (tm.Success)
        {
            var h = int.Parse(tm.Groups[1].Value);
            var mi = int.Parse(tm.Groups[2].Value);
            var se = tm.Groups[3].Success ? int.Parse(tm.Groups[3].Value) : 0;
            if (h < 24 && mi < 60 && se < 60)
                return (new TimeSpan(h, mi, se), currentFormat.Contains("h") ? null : (tm.Groups[3].Success ? "hh:mm:ss" : FmtZeit));
        }
        if (s.Equals("wahr", StringComparison.OrdinalIgnoreCase)) return (true, null);
        if (s.Equals("falsch", StringComparison.OrdinalIgnoreCase)) return (false, null);

        return (input, null);
    }

    /// <summary>Deutsche Zahl: 1234,5 / 1.234,5 / -3 / 1e3</summary>
    public static bool TryNumber(string s, out double n)
    {
        s = s.Trim();
        n = 0;
        if (s.Length == 0) return false;
        // "1.12" wäre im Deutschen kein Dezimalbruch, sondern eher ein Datum → nur korrekte Tausenderpunkte zulassen
        if (s.Contains('.') && !Regex.IsMatch(s, @"^-?\d{1,3}(\.\d{3})+(,\d+)?$")) return false;
        return double.TryParse(s, NumberStyles.Float | NumberStyles.AllowThousands, De, out n);
    }

    static readonly Regex FirstRef = new(@"(?<![A-Za-z_!])\$?([A-Z]{1,3})\$?(\d+)(?![\d(])");

    /// <summary>Wie Excel: =HEUTE() bekommt ein Datumsformat, =A1+7 übernimmt das Format von A1.</summary>
    static void AutoFormatFormula(IXLCell cell)
    {
        var cur = cell.Style.NumberFormat.Format ?? "";
        if (cur.Length > 0 && cur != "General") return;
        if (cell.Style.NumberFormat.NumberFormatId > 0) return;
        var f = cell.FormulaA1.ToUpperInvariant();
        if (f.Contains("NOW(")) { cell.Style.NumberFormat.Format = "dd.mm.yyyy hh:mm"; return; }
        if (Regex.IsMatch(f, @"\b(TODAY|DATE|EDATE|EOMONTH|WORKDAY)\(")) { cell.Style.NumberFormat.Format = FmtDatum; return; }
        if (f.Contains("COUNT") || f.Contains("DAYS") || f.Contains("LEN") || f.Contains('!')) return;
        var m = FirstRef.Match(f);
        if (!m.Success) return;
        try
        {
            var sf = cell.Worksheet.Cell(m.Groups[1].Value + m.Groups[2].Value).Style.NumberFormat.Format ?? "";
            if (IsDateFormat(sf) && Regex.IsMatch(f, @"[*/]")) return;   // Datum * x ist kein Datum
            if (sf.Length > 0 && sf != "General") cell.Style.NumberFormat.Format = sf;
        }
        catch { }
    }

    public static bool IsDateFormat(string f)
    {
        if (string.IsNullOrEmpty(f)) return false;
        var x = Regex.Replace(f, "\"[^\"]*\"|\\[[^\\]]*\\]", "").ToLowerInvariant();
        return x.Contains("yy") || x.Contains("dd") || (x.Contains('d') && x.Contains('m'));
    }

    /// <summary>Was in der Bearbeitungsleiste steht (Formel auf Deutsch oder der Rohwert).</summary>
    public static string EditText(IXLCell cell)
    {
        if (cell.HasFormula) return "=" + FormulaLang.ToDisplay(cell.FormulaA1);
        var v = cell.Value;
        return v.Type switch
        {
            XLDataType.Blank => "",
            XLDataType.Number => FormatEditNumber(cell, v.GetNumber()),
            XLDataType.Boolean => v.GetBoolean() ? "WAHR" : "FALSCH",
            XLDataType.DateTime => v.GetDateTime().TimeOfDay == TimeSpan.Zero
                ? v.GetDateTime().ToString("dd.MM.yyyy", De) : v.GetDateTime().ToString("dd.MM.yyyy HH:mm", De),
            XLDataType.TimeSpan => v.GetTimeSpan().ToString(@"hh\:mm", De),
            XLDataType.Error => v.GetError().ToString(),
            _ => v.ToString(De)
        };
    }

    static string FormatEditNumber(IXLCell cell, double d)
    {
        var f = cell.Style.NumberFormat.Format ?? "";
        if (f.Contains('%')) return (d * 100).ToString("0.##########", De) + " %";
        return d.ToString("0.##########", De);
    }

    /// <summary>Text, wie er in der Zelle angezeigt wird.</summary>
    public static string Display(IXLCell cell, out bool isNumber)
    {
        isNumber = false;
        XLCellValue v;
        try { v = cell.Value; }
        catch { return "#FEHLER"; }
        switch (v.Type)
        {
            case XLDataType.Blank: return "";
            case XLDataType.Text: return v.GetText();
            case XLDataType.Boolean: return v.GetBoolean() ? "WAHR" : "FALSCH";
            case XLDataType.Error: return ErrorText(v.GetError());
        }
        isNumber = true;
        var fmtId = cell.Style.NumberFormat.NumberFormatId;
        var fmt = cell.Style.NumberFormat.Format;
        if (string.IsNullOrEmpty(fmt) && fmtId <= 0 && v.Type == XLDataType.Number)
            return General(v.GetNumber());
        try
        {
            var s = cell.GetFormattedString(De);
            return s;
        }
        catch
        {
            return v.Type == XLDataType.Number ? General(v.GetNumber()) : v.ToString(De);
        }
    }

    static string General(double d)
    {
        if (d == Math.Floor(d) && Math.Abs(d) < 1e11) return d.ToString("0", De);
        var s = d.ToString("0.#########", De);
        return s.Length > 12 ? d.ToString("G10", De) : s;
    }

    static string ErrorText(XLError e) => e switch
    {
        XLError.DivisionByZero => "#DIV/0!",
        XLError.NameNotRecognized => "#NAME?",
        XLError.NoValueAvailable => "#NV",
        XLError.NullValue => "#NULL!",
        XLError.NumberInvalid => "#ZAHL!",
        XLError.CellReference => "#BEZUG!",
        XLError.IncompatibleValue => "#WERT!",
        _ => "#FEHLER"
    };

    /// <summary>Spaltenname: 1 → A, 27 → AA</summary>
    public static string ColName(int c)
    {
        var s = "";
        while (c > 0) { c--; s = (char)('A' + c % 26) + s; c /= 26; }
        return s;
    }
}
