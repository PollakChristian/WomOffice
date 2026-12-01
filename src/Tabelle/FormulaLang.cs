using System.Globalization;
using System.Text;

namespace WomOffice.Tabelle;

/// <summary>
/// Übersetzt Formeln zwischen der deutschen Schreibweise (wie im deutschen Excel: =SUMME(A1:A3;2,5))
/// und der Schreibweise in der Datei (=SUM(A1:A3,2.5)). Englische Namen werden ebenfalls verstanden.
/// </summary>
public static class FormulaLang
{
    /// <summary>Deutsch → Englisch (Datei). Die Liste ist zugleich die Funktionshilfe.</summary>
    public static readonly (string De, string En, string Hilfe)[] Functions =
    {
        ("SUMME", "SUM", "Zählt Zahlen zusammen: =SUMME(A1:A10)"),
        ("MITTELWERT", "AVERAGE", "Durchschnitt: =MITTELWERT(A1:A10)"),
        ("MIN", "MIN", "Kleinster Wert: =MIN(A1:A10)"),
        ("MAX", "MAX", "Größter Wert: =MAX(A1:A10)"),
        ("ANZAHL", "COUNT", "Anzahl der Zahlen: =ANZAHL(A1:A10)"),
        ("ANZAHL2", "COUNTA", "Anzahl gefüllter Zellen: =ANZAHL2(A1:A10)"),
        ("WENN", "IF", "Wenn-Dann: =WENN(A1>100;\"teuer\";\"günstig\")"),
        ("SUMMEWENN", "SUMIF", "Summe mit Bedingung: =SUMMEWENN(A1:A10;\"Lebensmittel\";B1:B10)"),
        ("ZÄHLENWENN", "COUNTIF", "Zählen mit Bedingung: =ZÄHLENWENN(A1:A10;\"ja\")"),
        ("RUNDEN", "ROUND", "Runden: =RUNDEN(A1;2)"),
        ("HEUTE", "TODAY", "Heutiges Datum: =HEUTE()"),
        ("JETZT", "NOW", "Datum und Uhrzeit: =JETZT()"),
        ("SVERWEIS", "VLOOKUP", "In Tabelle nachschlagen: =SVERWEIS(\"Brot\";A1:B20;2;FALSCH)"),
        ("WENNFEHLER", "IFERROR", "Fehler abfangen: =WENNFEHLER(A1/B1;0)"),
        ("PRODUKT", "PRODUCT", "Multipliziert: =PRODUKT(A1:A3)"),
        ("ABS", "ABS", "Betrag ohne Vorzeichen: =ABS(A1)"),
        ("AUFRUNDEN", "ROUNDUP", "Aufrunden: =AUFRUNDEN(A1;0)"),
        ("ABRUNDEN", "ROUNDDOWN", "Abrunden: =ABRUNDEN(A1;0)"),
        ("GANZZAHL", "INT", "Ganze Zahl: =GANZZAHL(A1)"),
        ("REST", "MOD", "Rest einer Division: =REST(A1;2)"),
        ("WURZEL", "SQRT", "Quadratwurzel: =WURZEL(A1)"),
        ("POTENZ", "POWER", "Potenz: =POTENZ(2;10)"),
        ("UND", "AND", "Alle Bedingungen erfüllt: =UND(A1>0;B1>0)"),
        ("ODER", "OR", "Eine Bedingung erfüllt: =ODER(A1>0;B1>0)"),
        ("NICHT", "NOT", "Verneinung: =NICHT(A1>0)"),
        ("SUMMEWENNS", "SUMIFS", "Summe mit mehreren Bedingungen"),
        ("ZÄHLENWENNS", "COUNTIFS", "Zählen mit mehreren Bedingungen"),
        ("MITTELWERTWENN", "AVERAGEIF", "Durchschnitt mit Bedingung"),
        ("ANZAHLLEEREZELLEN", "COUNTBLANK", "Anzahl leerer Zellen"),
        ("MEDIAN", "MEDIAN", "Mittlerer Wert: =MEDIAN(A1:A10)"),
        ("RANG", "RANK", "Rangfolge: =RANG(A1;A1:A10)"),
        ("KÜRZEN", "TRUNC", "Nachkommastellen abschneiden"),
        ("DATUM", "DATE", "Datum bilden: =DATUM(2026;12;24)"),
        ("JAHR", "YEAR", "Jahr eines Datums: =JAHR(A1)"),
        ("MONAT", "MONTH", "Monat eines Datums: =MONAT(A1)"),
        ("TAG", "DAY", "Tag eines Datums: =TAG(A1)"),
        ("WOCHENTAG", "WEEKDAY", "Wochentag (1 = Sonntag): =WOCHENTAG(A1;2)"),
        ("TAGE", "DAYS", "Tage zwischen zwei Daten: =TAGE(B1;A1)"),
        ("EDATUM", "EDATE", "Datum plus Monate: =EDATUM(A1;3)"),
        ("MONATSENDE", "EOMONTH", "Letzter Tag des Monats: =MONATSENDE(A1;0)"),
        ("NETTOARBEITSTAGE", "NETWORKDAYS", "Arbeitstage zwischen zwei Daten"),
        ("STUNDE", "HOUR", "Stunde einer Uhrzeit"),
        ("MINUTE", "MINUTE", "Minute einer Uhrzeit"),
        ("RMZ", "PMT", "Monatsrate eines Kredits: =RMZ(5%/12;60;-10000)"),
        ("ZW", "FV", "Zukunftswert (Sparplan)"),
        ("BW", "PV", "Barwert"),
        ("ZINS", "RATE", "Zinssatz"),
        ("VERKETTEN", "CONCATENATE", "Texte verbinden: =VERKETTEN(A1;\" \";B1)"),
        ("TEXT", "TEXT", "Zahl als Text: =TEXT(A1;\"0,00\")"),
        ("LÄNGE", "LEN", "Anzahl Zeichen: =LÄNGE(A1)"),
        ("LINKS", "LEFT", "Zeichen von links: =LINKS(A1;3)"),
        ("RECHTS", "RIGHT", "Zeichen von rechts: =RECHTS(A1;3)"),
        ("TEIL", "MID", "Zeichen aus der Mitte: =TEIL(A1;2;3)"),
        ("GROSS", "UPPER", "In Großbuchstaben"),
        ("KLEIN", "LOWER", "In Kleinbuchstaben"),
        ("GLÄTTEN", "TRIM", "Überzählige Leerzeichen entfernen"),
        ("WECHSELN", "SUBSTITUTE", "Text ersetzen: =WECHSELN(A1;\"alt\";\"neu\")"),
        ("ERSETZEN", "REPLACE", "Zeichen an Position ersetzen"),
        ("FINDEN", "FIND", "Position eines Textes (Groß/klein beachten)"),
        ("SUCHEN", "SEARCH", "Position eines Textes"),
        ("WERT", "VALUE", "Text in Zahl umwandeln"),
        ("WIEDERHOLEN", "REPT", "Text wiederholen"),
        ("ZEICHEN", "CHAR", "Zeichen zu einem Code"),
        ("ISTLEER", "ISBLANK", "Ist die Zelle leer?"),
        ("ISTZAHL", "ISNUMBER", "Ist es eine Zahl?"),
        ("ISTTEXT", "ISTEXT", "Ist es Text?"),
        ("ISTFEHLER", "ISERROR", "Ist es ein Fehler?"),
        ("INDEX", "INDEX", "Wert an Position: =INDEX(A1:C10;2;3)"),
        ("VERGLEICH", "MATCH", "Position eines Wertes: =VERGLEICH(\"Brot\";A1:A20;0)"),
        ("WVERWEIS", "HLOOKUP", "Waagerecht nachschlagen"),
        ("WAHL", "CHOOSE", "Wert aus Liste wählen: =WAHL(2;\"a\";\"b\";\"c\")"),
        ("ZUFALLSZAHL", "RAND", "Zufallszahl zwischen 0 und 1"),
        ("ZUFALLSBEREICH", "RANDBETWEEN", "Zufällige ganze Zahl: =ZUFALLSBEREICH(1;6)"),
        ("KGRÖSSTE", "LARGE", "k-größter Wert"),
        ("KKLEINSTE", "SMALL", "k-kleinster Wert"),
        ("TEILERGEBNIS", "SUBTOTAL", "Teilergebnis"),
        ("SUMMENPRODUKT", "SUMPRODUCT", "Summe der Produkte: =SUMMENPRODUKT(A1:A5;B1:B5)"),
        ("OBERGRENZE", "CEILING", "Auf Vielfaches aufrunden"),
        ("UNTERGRENZE", "FLOOR", "Auf Vielfaches abrunden"),
        ("PI", "PI", "Die Zahl Pi"),
        ("WAHR", "TRUE", "Wahrheitswert WAHR"),
        ("FALSCH", "FALSE", "Wahrheitswert FALSCH"),
    };

    static readonly Dictionary<string, string> DeToEn = new(StringComparer.OrdinalIgnoreCase);
    static readonly Dictionary<string, string> EnToDe = new(StringComparer.OrdinalIgnoreCase);

    static FormulaLang()
    {
        foreach (var (de, en, _) in Functions)
        {
            DeToEn[de] = en;
            EnToDe.TryAdd(en, de);
        }
        // Schreibweisen ohne Umlaut zulassen
        DeToEn["ZAEHLENWENN"] = "COUNTIF"; DeToEn["ZAEHLENWENNS"] = "COUNTIFS"; DeToEn["LAENGE"] = "LEN";
        DeToEn["GLAETTEN"] = "TRIM"; DeToEn["KUERZEN"] = "TRUNC"; DeToEn["KGROESSTE"] = "LARGE";
    }

    /// <summary>Deutsche Eingabe (ohne „=“) → Formel für die Datei (ohne „=“).</summary>
    public static string ToFile(string de) => Translate(de, toEnglish: true);

    /// <summary>Formel aus der Datei (ohne „=“) → deutsche Anzeige (ohne „=“).</summary>
    public static string ToDisplay(string en) => Translate(en, toEnglish: false);

    static string Translate(string s, bool toEnglish)
    {
        var sb = new StringBuilder(s.Length + 8);
        var i = 0;
        while (i < s.Length)
        {
            var c = s[i];
            if (c == '"')
            {
                // Text in Anführungszeichen unverändert übernehmen ("" = Anführungszeichen im Text)
                var j = i + 1;
                while (j < s.Length)
                {
                    if (s[j] == '"') { if (j + 1 < s.Length && s[j + 1] == '"') { j += 2; continue; } break; }
                    j++;
                }
                sb.Append(s, i, Math.Min(j + 1, s.Length) - i);
                i = j + 1;
                continue;
            }
            if (c == '\'')
            {
                // Blattname in Hochkommas: 'Blatt 1'!A1
                var j = s.IndexOf('\'', i + 1);
                while (j > 0 && j + 1 < s.Length && s[j + 1] == '\'') j = s.IndexOf('\'', j + 2);
                if (j < 0) j = s.Length - 1;
                sb.Append(s, i, j - i + 1);
                i = j + 1;
                continue;
            }
            if (char.IsLetter(c) || c == '_')
            {
                var j = i;
                while (j < s.Length && (char.IsLetterOrDigit(s[j]) || s[j] == '_' || s[j] == '.')) j++;
                var word = s[i..j];
                var next = j < s.Length ? s[j] : '\0';
                if (next == '(')
                {
                    var name = word;
                    var prefix = "";
                    if (!toEnglish && name.StartsWith("_xlfn.", StringComparison.OrdinalIgnoreCase)) { name = name[6..]; }
                    var map = toEnglish ? DeToEn : EnToDe;
                    sb.Append(prefix).Append(map.TryGetValue(name, out var t) ? t : name.ToUpperInvariant());
                }
                else if (next != '!' && (word.Equals("WAHR", StringComparison.OrdinalIgnoreCase) || word.Equals("TRUE", StringComparison.OrdinalIgnoreCase)))
                    sb.Append(toEnglish ? "TRUE" : "WAHR");
                else if (next != '!' && (word.Equals("FALSCH", StringComparison.OrdinalIgnoreCase) || word.Equals("FALSE", StringComparison.OrdinalIgnoreCase)))
                    sb.Append(toEnglish ? "FALSE" : "FALSCH");
                else
                    sb.Append(LooksLikeReference(word) ? word.ToUpperInvariant() : word);
                i = j;
                continue;
            }
            if (char.IsDigit(c) || (c == (toEnglish ? ',' : '.') && i + 1 < s.Length && char.IsDigit(s[i + 1]) && (i == 0 || !char.IsLetterOrDigit(s[i - 1]))))
            {
                // Zahl: Dezimaltrennzeichen tauschen. Zellbezüge wie A1 wurden oben schon als Wort übernommen.
                var j = i;
                while (j < s.Length && (char.IsDigit(s[j]) || s[j] == (toEnglish ? ',' : '.') ||
                       ((s[j] == 'E' || s[j] == 'e') && j + 1 < s.Length && (char.IsDigit(s[j + 1]) || s[j + 1] == '-' || s[j + 1] == '+')) ||
                       ((s[j] == '-' || s[j] == '+') && j > i && (s[j - 1] == 'E' || s[j - 1] == 'e'))))
                {
                    // Bei der deutschen Eingabe ist "1,5" eine Zahl – aber "A1;5" nicht betroffen, weil ";" der Trenner ist
                    if (s[j] == (toEnglish ? ',' : '.') && (j + 1 >= s.Length || !char.IsDigit(s[j + 1]))) break;
                    j++;
                }
                var num = s[i..j];
                // Zeilenbereiche wie 1:3 bleiben gleich
                sb.Append(toEnglish ? num.Replace(',', '.') : num.Replace('.', ','));
                i = j;
                continue;
            }
            if (toEnglish && c == ';') { sb.Append(','); i++; continue; }
            if (!toEnglish && c == ',') { sb.Append(';'); i++; continue; }
            sb.Append(c);
            i++;
        }
        return sb.ToString();
    }

    static bool LooksLikeReference(string w)
    {
        var i = 0;
        if (i < w.Length && w[i] == '$') i++;
        var letters = 0;
        while (i < w.Length && char.IsAsciiLetter(w[i])) { i++; letters++; }
        if (letters is 0 or > 3) return false;
        if (i < w.Length && w[i] == '$') i++;
        var digits = 0;
        while (i < w.Length && char.IsAsciiDigit(w[i])) { i++; digits++; }
        return digits > 0 && i == w.Length;
    }

    /// <summary>Funktionsname für die Anzeige (z. B. für die Hilfe-Liste).</summary>
    public static string GermanName(string en) => EnToDe.TryGetValue(en, out var d) ? d : en;
}
