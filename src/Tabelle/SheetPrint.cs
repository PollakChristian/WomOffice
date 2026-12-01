using System.Windows;
using System.Windows.Documents;
using System.Windows.Media;
using ClosedXML.Excel;

namespace WomOffice.Tabelle;

/// <summary>Baut aus einem Tabellenbereich ein druckbares Dokument (mit dünnen Gitterlinien).</summary>
public static class SheetPrint
{
    public static FlowDocument Build(IXLWorksheet ws, IXLRange range, string title, out bool landscape)
    {
        var a = range.RangeAddress;
        int r1 = a.FirstAddress.RowNumber, c1 = a.FirstAddress.ColumnNumber, r2 = a.LastAddress.RowNumber, c2 = a.LastAddress.ColumnNumber;
        var cols = Enumerable.Range(c1, c2 - c1 + 1).Where(c => !ws.Column(c).IsHidden).ToList();
        var widths = cols.Select(c => SheetGrid.WidthToPx(ws.Column(c).Width)).ToList();
        var total = widths.Sum();

        var margin = 15 * Units.Mm;
        var portraitW = Units.A4W - 2 * margin;
        landscape = total > portraitW;
        var pageW = landscape ? Units.A4H : Units.A4W;
        var pageH = landscape ? Units.A4W : Units.A4H;
        var avail = pageW - 2 * margin;
        var scale = Math.Max(0.4, Math.Min(1, avail / total));

        var doc = new FlowDocument
        {
            PageWidth = pageW, PageHeight = pageH, PagePadding = new Thickness(margin), ColumnWidth = pageW,
            FontFamily = new FontFamily("Calibri, Segoe UI"), FontSize = 11 * 96 / 72.0 * scale
        };
        doc.Blocks.Add(new Paragraph(new Run(title)) { FontSize = 9 * 96 / 72.0, Foreground = Brushes.Gray, Margin = new Thickness(0, 0, 0, 6) });

        var table = new Table { CellSpacing = 0, BorderBrush = Brushes.LightGray, BorderThickness = new Thickness(0.5, 0.5, 0, 0) };
        foreach (var w in widths) table.Columns.Add(new TableColumn { Width = new GridLength(w * scale) });
        var group = new TableRowGroup();
        table.RowGroups.Add(group);

        var merges = ws.MergedRanges.Select(m => m.RangeAddress).ToList();

        for (var r = r1; r <= r2; r++)
        {
            if (ws.Row(r).IsHidden) continue;
            var row = new TableRow();
            foreach (var c in cols)
            {
                var m = merges.FirstOrDefault(x => r >= x.FirstAddress.RowNumber && r <= x.LastAddress.RowNumber && c >= x.FirstAddress.ColumnNumber && c <= x.LastAddress.ColumnNumber);
                if (m != null && !(m.FirstAddress.RowNumber == r && m.FirstAddress.ColumnNumber == c))
                    continue; // von einer verbundenen Zelle überdeckt
                var cell = ws.Cell(r, c);
                var text = CellText.Display(cell, out var isNumber);
                var st = cell.Style;
                var p = new Paragraph { Margin = new Thickness(0) };
                if (text.Length > 0)
                {
                    var run = new Run(text);
                    if (st.Font.Bold) run.FontWeight = FontWeights.Bold;
                    if (st.Font.Italic) run.FontStyle = FontStyles.Italic;
                    if (st.Font.Underline != XLFontUnderlineValues.None) run.TextDecorations = TextDecorations.Underline;
                    if (Math.Abs(st.Font.FontSize - 11) > 0.1 && st.Font.FontSize > 0) run.FontSize = st.Font.FontSize * 96 / 72 * scale;
                    var fc = XlColors.ToWpf(st.Font.FontColor, Colors.Black);
                    if (fc != Colors.Black) run.Foreground = new SolidColorBrush(fc);
                    p.Inlines.Add(run);
                }
                var h = st.Alignment.Horizontal;
                p.TextAlignment = h switch
                {
                    XLAlignmentHorizontalValues.Center or XLAlignmentHorizontalValues.CenterContinuous => TextAlignment.Center,
                    XLAlignmentHorizontalValues.Right => TextAlignment.Right,
                    XLAlignmentHorizontalValues.General when isNumber => TextAlignment.Right,
                    _ => TextAlignment.Left
                };
                var tc = new TableCell(p)
                {
                    Padding = new Thickness(3 * scale, 1, 3 * scale, 1),
                    BorderBrush = Brushes.LightGray, BorderThickness = new Thickness(0, 0, 0.5, 0.5)
                };
                if (m != null)
                {
                    tc.ColumnSpan = cols.Count(x => x >= m.FirstAddress.ColumnNumber && x <= m.LastAddress.ColumnNumber);
                    tc.RowSpan = Math.Max(1, m.LastAddress.RowNumber - m.FirstAddress.RowNumber + 1);
                }
                if (st.Fill.PatternType != XLFillPatternValues.None)
                    tc.Background = new SolidColorBrush(XlColors.ToWpf(st.Fill.BackgroundColor, Colors.White));
                // Rahmen aus der Datei kräftiger
                var b = st.Border;
                if (b.BottomBorder != XLBorderStyleValues.None || b.RightBorder != XLBorderStyleValues.None ||
                    b.TopBorder != XLBorderStyleValues.None || b.LeftBorder != XLBorderStyleValues.None)
                {
                    tc.BorderBrush = Brushes.Black;
                    tc.BorderThickness = new Thickness(
                        b.LeftBorder != XLBorderStyleValues.None ? 1 : 0, b.TopBorder != XLBorderStyleValues.None ? 1 : 0,
                        b.RightBorder != XLBorderStyleValues.None ? 1 : 0.5, b.BottomBorder switch
                        {
                            XLBorderStyleValues.None => 0.5,
                            XLBorderStyleValues.Double or XLBorderStyleValues.Thick => 2.5,
                            XLBorderStyleValues.Medium => 1.5,
                            _ => 1
                        });
                }
                row.Cells.Add(tc);
            }
            group.Rows.Add(row);
        }
        doc.Blocks.Add(table);
        return doc;
    }
}
