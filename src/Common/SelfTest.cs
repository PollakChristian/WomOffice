using System.Text;
using System.Windows;
using System.Windows.Documents;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Xps.Packaging;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using WomOffice.Tabelle;
using WomOffice.Text;

namespace WomOffice;

/// <summary>
/// Versteckter Selbsttest für die Entwicklung:  WomText.exe /selbsttest C:\Ordner
/// Prüft Lesen/Schreiben von .docx/.xlsx, Brief, Formeln und den Druckaufbau (als XPS) ohne Benutzeroberfläche.
/// </summary>
public static class SelfTest
{
    static readonly StringBuilder Log = new();
    static int _fail;

    static void Check(string name, bool ok, string detail = "")
    {
        if (!ok) _fail++;
        Log.AppendLine((ok ? "OK    " : "FEHLER") + "  " + name + (detail.Length > 0 ? "  – " + detail : ""));
    }

    public static int Run(string dir)
    {
        Directory.CreateDirectory(dir);
        void Step(string name, Action a)
        {
            try { a(); }
            catch (Exception ex) { Check(name, false, ex.GetType().Name + ": " + ex.Message + "\n" + ex.StackTrace); }
        }
        Step("Brief", () => TestLetter(dir));
        Step("Dokument", () => TestRichDoc(dir));
        Step("Fremde Dateien", () => TestForeign(dir));
        Step("Tabelle", () => TestSheet(dir));
        Log.AppendLine(_fail == 0 ? "\nALLES OK" : $"\n{_fail} FEHLER");
        File.WriteAllText(Path.Combine(dir, "selbsttest.txt"), Log.ToString(), Encoding.UTF8);
        return _fail;
    }

    static string Text(FlowDocument d) => new TextRange(d.ContentStart, d.ContentEnd).Text;

    static string Validate(string file)
    {
        using var doc = WordprocessingDocument.Open(file, false);
        var errs = new OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Office2016).Validate(doc).Take(5)
            .Select(e => e.Description + " @ " + e.Path?.XPath).ToList();
        return string.Join(" | ", errs);
    }

    static void TestLetter(string dir)
    {
        var data = new LetterData
        {
            Absender = new Absender { Name = "Max Mustermann", Strasse = "Musterweg 1", Ort = "12345 Musterstadt", Telefon = "0123 456", Email = "max@example.org" },
            Empfaenger = "Stadtwerke Beispiel\nKundenservice\nPostfach 10\n54321 Beispielstadt",
            Ort = "Musterstadt", Betreff = "Kündigung Vertrag 4711", Anrede = "Sehr geehrte Damen und Herren,"
        };
        var (doc, page) = Letter.Build(data);
        var f = Path.Combine(dir, "brief.docx");
        DocxWriter.Save(doc, page, f, null);
        Check("Brief gespeichert", File.Exists(f));
        Check("Brief gültig (OpenXML)", Validate(f) is var v && v.Length == 0, v);
        var back = DocxReader.Load(f, out var r);
        var t = Text(back);
        Check("Brief: Empfänger", t.Contains("Kundenservice") && t.Contains("54321 Beispielstadt"));
        Check("Brief: Betreff fett", AllRuns(back).Any(x => x.Text.Contains("Kündigung") && x.FontWeight == FontWeights.Bold));
        Check("Brief: Seitenränder", Math.Abs(r.Page.Left - page.Left) < 1 && Math.Abs(r.Page.Top - page.Top) < 1,
            $"links {r.Page.Left:0.0} / oben {r.Page.Top:0.0}");
        // Position der Anschrift (oberer Rand + Abstände) ≈ 57,7 mm
        var y = r.Page.Top;
        foreach (var b in back.Blocks.OfType<Paragraph>())
        {
            if (new TextRange(b.ContentStart, b.ContentEnd).Text.Contains("Stadtwerke")) { y += b.Margin.Top; break; }
            y += b.Margin.Top + (double.IsNaN(b.LineHeight) ? 0 : b.LineHeight) + b.Margin.Bottom;
        }
        Check("Brief: Anschrift im Fenster", Math.Abs(y / Units.Mm - 57.7) < 1.5, $"{y / Units.Mm:0.0} mm");
        XpsOut(back, r.Page, Path.Combine(dir, "brief.xps"));
    }

    static IEnumerable<Run> AllRuns(FlowDocument d)
    {
        for (var p = d.ContentStart; p != null && p.CompareTo(d.ContentEnd) < 0; p = p.GetNextContextPosition(LogicalDirection.Forward))
            if (p.GetAdjacentElement(LogicalDirection.Forward) is Run r) yield return r;
    }

    static void TestRichDoc(string dir)
    {
        var doc = new FlowDocument { FontFamily = new FontFamily("Calibri"), FontSize = Units.PtToDip(11), TextAlignment = TextAlignment.Left };
        doc.Blocks.Add(new Paragraph(new Run("Überschrift")) { FontSize = Units.PtToDip(16), FontWeight = FontWeights.Bold, Tag = new ParaTag("Heading1") });
        var p = new Paragraph();
        p.Inlines.Add(new Run("normal "));
        p.Inlines.Add(new Bold(new Run("fett ")));
        p.Inlines.Add(new Italic(new Run("kursiv ")));
        p.Inlines.Add(new Underline(new Run("unterstrichen")));
        p.Inlines.Add(new Run(" rot") { Foreground = Brushes.Red, Background = Brushes.Yellow });
        p.Inlines.Add(new LineBreak());
        p.Inlines.Add(new Run("Tab\tdanach"));
        doc.Blocks.Add(p);
        var list = new List { MarkerStyle = TextMarkerStyle.Decimal };
        list.ListItems.Add(new ListItem(new Paragraph(new Run("Eins"))));
        var two = new ListItem(new Paragraph(new Run("Zwei")));
        var sub = new List { MarkerStyle = TextMarkerStyle.Disc };
        sub.ListItems.Add(new ListItem(new Paragraph(new Run("Zwei-A"))));
        two.Blocks.Add(sub);
        list.ListItems.Add(two);
        doc.Blocks.Add(list);
        var table = new Table { BorderThickness = new Thickness(0.75, 0.75, 0, 0), BorderBrush = Brushes.Black };
        table.Columns.Add(new TableColumn { Width = new GridLength(150) });
        table.Columns.Add(new TableColumn { Width = new GridLength(150) });
        var g = new TableRowGroup();
        for (var i = 0; i < 3; i++)
        {
            var row = new TableRow();
            row.Cells.Add(new TableCell(new Paragraph(new Run($"A{i}"))) { BorderThickness = new Thickness(0, 0, 0.75, 0.75), BorderBrush = Brushes.Black });
            row.Cells.Add(new TableCell(new Paragraph(new Run($"B{i}"))) { BorderThickness = new Thickness(0, 0, 0.75, 0.75), BorderBrush = Brushes.Black, Background = Brushes.LightBlue });
            g.Rows.Add(row);
        }
        table.RowGroups.Add(g);
        doc.Blocks.Add(table);
        // Bild
        var bmp = new RenderTargetBitmap(40, 20, 96, 96, PixelFormats.Pbgra32);
        var dv = new DrawingVisual();
        using (var dc = dv.RenderOpen()) dc.DrawRectangle(Brushes.Teal, null, new Rect(0, 0, 40, 20));
        bmp.Render(dv);
        var enc = new PngBitmapEncoder();
        enc.Frames.Add(BitmapFrame.Create(bmp));
        using var ms = new MemoryStream();
        enc.Save(ms);
        var img = ImageHelper.Create(ms.ToArray(), 80, 40)!;
        doc.Blocks.Add(new Paragraph(new InlineUIContainer(img)) { BreakPageBefore = true });
        doc.Blocks.Add(new Paragraph(new Run("Ende")) { TextAlignment = TextAlignment.Right, LineHeight = Units.PtToDip(11) * 1.17 * 1.5, LineStackingStrategy = LineStackingStrategy.BlockLineHeight, Tag = new ParaTag(null, 1.5) });

        var f = Path.Combine(dir, "dokument.docx");
        DocxWriter.Save(doc, new PageSetup(), f, null);
        Check("Dokument gültig (OpenXML)", Validate(f) is var v && v.Length == 0, v);
        var back = DocxReader.Load(f, out var rdr);
        var runs = AllRuns(back).ToList();
        Check("Fett", runs.Any(r => r.Text.Contains("fett") && r.FontWeight == FontWeights.Bold));
        Check("Kursiv", runs.Any(r => r.Text.Contains("kursiv") && r.FontStyle == FontStyles.Italic));
        Check("Unterstrichen", runs.Any(r => r.Text.Contains("unterstrichen") && r.TextDecorations?.Count > 0));
        Check("Farbe + Textmarker", runs.Any(r => r.Text.Contains("rot") && r.Foreground is SolidColorBrush { Color: var c } && c == Colors.Red && r.Background != null));
        Check("Tabulator", runs.Any(r => r.Text.Contains('\t')));
        var lists = back.Blocks.OfType<List>().ToList();
        Check("Linksbündig", back.Blocks.OfType<Paragraph>().First().TextAlignment == TextAlignment.Left);
        Check("Liste nummeriert", lists.Count == 1 && lists[0].MarkerStyle == TextMarkerStyle.Decimal && lists[0].ListItems.Count == 2, $"{lists.Count} Listen");
        Check("Unterliste", lists.Count == 1 && lists[0].ListItems.LastListItem!.Blocks.OfType<List>().Any(l => l.MarkerStyle is TextMarkerStyle.Disc or TextMarkerStyle.Circle or TextMarkerStyle.Square));
        var tables = back.Blocks.OfType<Table>().ToList();
        Check("Tabelle 3×2", tables.Count == 1 && tables[0].RowGroups[0].Rows.Count == 3 && tables[0].RowGroups[0].Rows[0].Cells.Count == 2);
        Check("Zellfarbe", tables.Count == 1 && tables[0].RowGroups[0].Rows[0].Cells[1].Background != null);
        var imgs = AllParagraphsWith<InlineUIContainer>(back).ToList();
        var allUi = back.Blocks.OfType<Paragraph>().SelectMany(x => x.Inlines.OfType<InlineUIContainer>()).ToList();
        Check("Bild", allUi.Count == 1 && allUi[0].Child is System.Windows.Controls.Image { Width: > 79 and < 81 },
            $"gefunden {imgs.Count} (direkt {allUi.Count}), Breite {(allUi.FirstOrDefault()?.Child as System.Windows.Controls.Image)?.Width}, Hinweise: {string.Join(", ", rdr.Unsupported)}");
        Check("Seitenumbruch", back.Blocks.OfType<Paragraph>().Any(x => x.BreakPageBefore));
        Check("Überschrift-Vorlage", back.Blocks.OfType<Paragraph>().Any(x => (x.Tag as ParaTag)?.Style == "Heading1"));
        Check("Zeilenabstand 1,5", back.Blocks.OfType<Paragraph>().Any(x => (x.Tag as ParaTag)?.LineAuto is > 1.49 and < 1.51));

        // Erneut speichern mit Erhalt des Originals (wie nach Öffnen einer Word-Datei)
        var f2 = Path.Combine(dir, "dokument-2.docx");
        ((Paragraph)back.Blocks.FirstBlock).Inlines.Add(new Run(" (geändert)"));
        DocxWriter.Save(back, new PageSetup(), f2, f);
        Check("Erneut gespeichert gültig", Validate(f2) is var v2 && v2.Length == 0, v2);
        var back2 = DocxReader.Load(f2, out _);
        Check("Änderung erhalten", Text(back2).Contains("(geändert)") && Text(back2).Contains("Zwei-A"));
        Check("Keine doppelten Listen", back2.Blocks.OfType<List>().Count() == 1);

        // RTF
        var rtf = new MemoryStream();
        new TextRange(back.ContentStart, back.ContentEnd).Save(rtf, DataFormats.Rtf);
        Check("RTF", rtf.Length > 100);
        XpsOut(back, new PageSetup(), Path.Combine(dir, "dokument.xps"));
    }

    static IEnumerable<T> AllParagraphsWith<T>(FlowDocument d) where T : TextElement
    {
        for (var p = d.ContentStart; p != null && p.CompareTo(d.ContentEnd) < 0; p = p.GetNextContextPosition(LogicalDirection.Forward))
            if (p.GetAdjacentElement(LogicalDirection.Forward) is T t) yield return t;
    }

    /// <summary>Echte Dateien aus dem Ordner „proben“ (falls vorhanden) öffnen und wieder speichern.</summary>
    static void TestForeign(string dir)
    {
        var probe = Path.Combine(dir, "proben");
        if (!Directory.Exists(probe)) return;
        var outDir = Path.Combine(dir, "proben-ergebnis");
        Directory.CreateDirectory(outDir);
        foreach (var f in Directory.GetFiles(probe, "*.docx"))
        {
            var name = Path.GetFileName(f);
            try
            {
                var doc = DocxReader.Load(f, out var r);
                var len = Text(doc).Length;
                var o = Path.Combine(outDir, name);
                DocxWriter.Save(doc, r.Page, o, f);
                var v = Validate(o);
                var again = DocxReader.Load(o, out _);
                Check($"Word-Datei {name}", Text(again).Length >= len * 0.9, $"{len} Zeichen, Hinweise: {string.Join(", ", r.Unsupported)}{(v.Length > 0 ? " | Validierung: " + v : "")}");
                XpsOut(doc, r.Page, o + ".xps");
            }
            catch (Exception ex) { Check($"Word-Datei {name}", false, ex.Message); }
        }
        foreach (var f in Directory.GetFiles(probe, "*.xlsx"))
        {
            var name = Path.GetFileName(f);
            try
            {
                using var wb = new XLWorkbook(new MemoryStream(File.ReadAllBytes(f)));
                var ws = wb.Worksheet(1);
                var cells = ws.CellsUsed().Count();
                var shown = ws.CellsUsed().Take(2000).Count(c => CellText.Display(c, out _).StartsWith("#"));
                var o = Path.Combine(outDir, name);
                wb.SaveAs(o);
                using var wb2 = new XLWorkbook(o);
                Check($"Excel-Datei {name}", wb2.Worksheet(1).CellsUsed().Count() == cells, $"{cells} Zellen, {shown} Fehlerwerte");
                var range = ws.RangeUsed();
                if (range != null) XpsOut(SheetPrint.Build(ws, range, name, out _), null, o + ".xps");
            }
            catch (Exception ex) { Check($"Excel-Datei {name}", false, ex.Message); }
        }
    }

    static void TestSheet(string dir)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Haushalt");
        CellText.Apply(ws.Cell("A1"), "Posten"); CellText.Apply(ws.Cell("B1"), "Betrag");
        CellText.Apply(ws.Cell("A2"), "Miete"); CellText.Apply(ws.Cell("B2"), "850,00 €");
        CellText.Apply(ws.Cell("A3"), "Strom"); CellText.Apply(ws.Cell("B3"), "72,5");
        CellText.Apply(ws.Cell("A4"), "Summe"); CellText.Apply(ws.Cell("B4"), "=SUMME(B2:B3)");
        CellText.Apply(ws.Cell("C2"), "=WENN(B2>500;\"hoch\";\"ok\")");
        CellText.Apply(ws.Cell("D2"), "1.12.2026"); CellText.Apply(ws.Cell("D3"), "=D2+30");
        ws.Range("A1:B1").Style.Font.Bold = true;
        ws.Range("A1:B4").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        var f = Path.Combine(dir, "tabelle.xlsx");
        wb.SaveAs(f);
        using var wb2 = new XLWorkbook(f);
        var w2 = wb2.Worksheet(1);
        Check("Summe", CellText.Display(w2.Cell("B4"), out _) == "922,50 €", CellText.Display(w2.Cell("B4"), out _));
        Check("WENN", CellText.Display(w2.Cell("C2"), out _) == "hoch");
        Check("Datum + 30", CellText.Display(w2.Cell("D3"), out _) == "31.12.2026", CellText.Display(w2.Cell("D3"), out _));
        Check("Formel deutsch", CellText.EditText(w2.Cell("B4")) == "=SUMME(B2:B3)");
        var mehrfach = Path.Combine(dir, "mehrfach.xlsx");
        for (var i = 1; i <= 3; i++)
        {
            ws.Cell("F1").Value = i;
            XlDatei.Speichern(wb, mehrfach);
            using var wbM = new XLWorkbook(mehrfach);
            Check($"Speichern Nr. {i} in derselben Sitzung", wbM.Worksheet(1).Cell("F1").Value.Equals(i));
        }
        var csv = Path.Combine(dir, "tabelle.csv");
        CsvIo.Save(w2, csv);
        using var wb3 = CsvIo.Load(csv);
        Check("CSV", CellText.Display(wb3.Worksheet(1).Cell("B4"), out _).StartsWith("922,5"), CellText.Display(wb3.Worksheet(1).Cell("B4"), out _));
        var nummern = Path.Combine(dir, "nummern.csv");
        const string inhalt = "PLZ;Artikel;Konto;Betrag\r\n01067;3E8;1234567890123456789;12,5\r\n";
        File.WriteAllText(nummern, inhalt);
        using (var wb4 = CsvIo.Load(nummern)) CsvIo.Save(wb4.Worksheet(1), nummern);
        Check("CSV: Nummern bleiben unverändert", File.ReadAllText(nummern) == inhalt, File.ReadAllText(nummern));
        XpsOut(SheetPrint.Build(w2, w2.RangeUsed()!, "Haushalt", out _), null, Path.Combine(dir, "tabelle.xps"));
    }

    static void XpsOut(FlowDocument doc, PageSetup? page, string file)
    {
        if (page != null)
        {
            doc.PageWidth = page.Width; doc.PageHeight = page.Height; doc.PagePadding = page.Padding; doc.ColumnWidth = page.Width;
        }
        if (File.Exists(file)) File.Delete(file);
        using var xps = new XpsDocument(file, FileAccess.ReadWrite);
        var writer = XpsDocument.CreateXpsDocumentWriter(xps);
        var pag = ((IDocumentPaginatorSource)doc).DocumentPaginator;
        writer.Write(pag);
        Check("Druckbild " + Path.GetFileName(file), pag.PageCount > 0, $"{pag.PageCount} Seite(n)");
    }
}
