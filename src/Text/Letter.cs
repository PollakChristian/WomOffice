using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;

namespace WomOffice.Text;

public class LetterData
{
    public Absender Absender { get; set; } = new();
    public string Empfaenger { get; set; } = "";
    public string Ort { get; set; } = "";
    public DateTime Datum { get; set; } = DateTime.Today;
    public string Betreff { get; set; } = "";
    public string Anrede { get; set; } = "Sehr geehrte Damen und Herren,";
    public string Gruss { get; set; } = "Mit freundlichen Grüßen";
}

/// <summary>
/// Brief nach DIN 5008 (Form B): Anschrift so platziert, dass sie im Fenster eines DIN-lang-Umschlags
/// sichtbar ist (Anschriftfeld ab 45 mm von oben, 20 mm vom linken Rand bzw. 25 mm Textrand).
/// </summary>
public static class Letter
{
    public const string SubjectTag = "raw:Betreff";
    public const string BodyTag = "raw:Brieftext";
    static readonly CultureInfo De = new("de-DE");
    const double Mm = Units.Mm;

    public static (FlowDocument, PageSetup) Build(LetterData d)
    {
        var page = new PageSetup { Left = 25 * Mm, Right = 20 * Mm, Top = 15 * Mm, Bottom = 20 * Mm };
        var doc = new FlowDocument { FontFamily = new FontFamily("Calibri"), FontSize = Units.PtToDip(11), TextAlignment = TextAlignment.Left };
        var navy = new SolidColorBrush(Color.FromRgb(0x0E, 0x25, 0x46));
        var gray = new SolidColorBrush(Color.FromRgb(0x5B, 0x6B, 0x7D));
        double y = page.Top;

        Paragraph Fixed(double lineHeight, double marginTop, TextAlignment align = TextAlignment.Left)
        {
            var p = new Paragraph
            {
                Margin = new Thickness(0, Math.Max(0, marginTop), 0, 0), TextAlignment = align,
                LineHeight = lineHeight, LineStackingStrategy = LineStackingStrategy.BlockLineHeight, Tag = new ParaTag(null)
            };
            doc.Blocks.Add(p);
            y += Math.Max(0, marginTop) + lineHeight;
            return p;
        }

        var a = d.Absender;
        // --- Briefkopf rechts oben
        if (a.Name.Trim().Length > 0)
        {
            var p = Fixed(22, 0, TextAlignment.Right);
            p.Inlines.Add(new Run(a.Name.Trim()) { FontSize = Units.PtToDip(14), FontWeight = FontWeights.SemiBold, Foreground = navy });
            p.FontSize = Units.PtToDip(14);
        }
        var line2 = string.Join("  ·  ", new[] { a.Strasse, a.Ort }.Where(s => s.Trim().Length > 0).Select(s => s.Trim()));
        if (line2.Length > 0) Small(Fixed(15, 0, TextAlignment.Right), line2, gray);
        var line3 = string.Join("  ·  ", new[] { a.Telefon.Trim().Length > 0 ? "Telefon " + a.Telefon.Trim() : "", a.Email.Trim() }.Where(s => s.Length > 0));
        if (line3.Length > 0) Small(Fixed(15, 0, TextAlignment.Right), line3, gray);

        // --- Rücksendeangabe (klein, direkt über der Anschrift)
        var back = string.Join(" · ", new[] { a.Name, a.Strasse, a.Ort }.Where(s => s.Trim().Length > 0).Select(s => s.Trim()));
        var rp = Fixed(12, 50 * Mm - y);
        if (back.Length > 0)
        {
            rp.Inlines.Add(new Run(back) { FontSize = Units.PtToDip(7), Foreground = gray, TextDecorations = TextDecorations.Underline });
        }
        rp.FontSize = Units.PtToDip(7);

        // --- Anschrift (max. 6 Zeilen)
        var lines = d.Empfaenger.Replace("\r", "").Split('\n').Select(s => s.TrimEnd()).Where((s, i) => i < 6).ToList();
        while (lines.Count > 0 && lines[^1].Length == 0) lines.RemoveAt(lines.Count - 1);
        if (lines.Count == 0) lines.Add("");
        var addr = Fixed(16, 57.7 * Mm - y);
        y += (lines.Count - 1) * 16;
        for (var i = 0; i < lines.Count; i++)
        {
            if (i > 0) addr.Inlines.Add(new LineBreak());
            addr.Inlines.Add(new Run(lines[i]));
        }

        // --- Ort, Datum (rechts)
        var datePara = new Paragraph(new Run((d.Ort.Trim().Length > 0 ? d.Ort.Trim() + ", " : "") + d.Datum.ToString("d. MMMM yyyy", De)))
        {
            Margin = new Thickness(0, Math.Max(16, 98.5 * Mm - y), 0, 0), TextAlignment = TextAlignment.Right, Tag = new ParaTag(null)
        };
        doc.Blocks.Add(datePara);

        // --- Betreff (fett), Anrede, Text, Gruß
        doc.Blocks.Add(new Paragraph(new Run(d.Betreff.Trim().Length > 0 ? d.Betreff.Trim() : "Betreff")) { FontWeight = FontWeights.Bold, Margin = new Thickness(0, 32, 0, 0), Tag = new ParaTag(SubjectTag) });
        doc.Blocks.Add(new Paragraph(new Run(d.Anrede.Trim())) { Margin = new Thickness(0, 32, 0, 0), Tag = new ParaTag(null) });
        doc.Blocks.Add(new Paragraph(new Run("Hier steht Ihr Text.")) { Margin = new Thickness(0, 16, 0, 0), Tag = new ParaTag(BodyTag) });
        doc.Blocks.Add(new Paragraph(new Run(d.Gruss.Trim())) { Margin = new Thickness(0, 16, 0, 0), Tag = new ParaTag(null) });
        doc.Blocks.Add(new Paragraph(new Run(a.Name.Trim())) { Margin = new Thickness(0, 48, 0, 0), Tag = new ParaTag(null) });
        return (doc, page);
    }

    static void Small(Paragraph p, string text, Brush brush)
    {
        p.Inlines.Add(new Run(text) { FontSize = Units.PtToDip(9.5), Foreground = brush });
        p.FontSize = Units.PtToDip(9.5);
    }

    /// <summary>Markiert „Hier steht Ihr Text.“, damit man gleich lostippen kann.</summary>
    public static void SelectBodyPlaceholder(RichTextBox rtb)
    {
        var p = rtb.Document.Blocks.OfType<Paragraph>().FirstOrDefault(x => (x.Tag as ParaTag)?.Style == BodyTag);
        if (p == null) return;
        rtb.Selection.Select(p.ContentStart.GetInsertionPosition(LogicalDirection.Forward), p.ContentEnd.GetInsertionPosition(LogicalDirection.Backward));
        rtb.Focus();
    }
}
