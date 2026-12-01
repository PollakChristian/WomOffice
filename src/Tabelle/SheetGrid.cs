using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using ClosedXML.Excel;

namespace WomOffice.Tabelle;

/// <summary>
/// Das Tabellenblatt: zeichnet die sichtbaren Zellen selbst (schnell, auch bei großen Dateien)
/// und kümmert sich um Auswahl, Tastatur, Bearbeiten, Ausfüllen und Spaltenbreiten.
/// </summary>
public class SheetGrid : Canvas
{
    public const int MaxRow = 1048576, MaxCol = 16384;
    const double RowHeadW = 46, ColHeadH = 24, ResizeGrip = 4;

    static readonly CultureInfo De = new("de-DE");
    static readonly Brush HeadBg = Freeze(new SolidColorBrush(Color.FromRgb(0xF2, 0xF5, 0xF9)));
    static readonly Brush HeadSel = Freeze(new SolidColorBrush(Color.FromRgb(0xD5, 0xEF, 0xF3)));
    static readonly Brush HeadText = Freeze(new SolidColorBrush(Color.FromRgb(0x5B, 0x6B, 0x7D)));
    static readonly Brush AccentB = Freeze(new SolidColorBrush(Color.FromRgb(0x1F, 0xB5, 0xC9)));
    static readonly Brush SelFill = Freeze(new SolidColorBrush(Color.FromArgb(0x26, 0x1F, 0xB5, 0xC9)));
    static readonly Pen GridPen = FreezePen(new Pen(new SolidColorBrush(Color.FromRgb(0xE1, 0xE5, 0xEA)), 1));
    static readonly Pen HeadPen = FreezePen(new Pen(new SolidColorBrush(Color.FromRgb(0xCF, 0xD7, 0xE0)), 1));
    static readonly Pen SelPen = FreezePen(new Pen(new SolidColorBrush(Color.FromRgb(0x13, 0x8A, 0x9C)), 2));
    static readonly Pen FillDragPen = FreezePen(new Pen(new SolidColorBrush(Color.FromRgb(0x13, 0x8A, 0x9C)), 1) { DashStyle = DashStyles.Dash });

    static Brush Freeze(Brush b) { b.Freeze(); return b; }
    static Pen FreezePen(Pen p) { p.Freeze(); return p; }

    IXLWorksheet? _ws;
    public IXLWorksheet? Sheet
    {
        get => _ws;
        set { CancelEdit(); _ws = value; ResetSizes(); TopRow = 1; LeftCol = 1; Active = Anchor = (1, 1); OnSelection(); InvalidateVisual(); }
    }

    public int TopRow { get; private set; } = 1;
    public int LeftCol { get; private set; } = 1;
    public (int R, int C) Active { get; private set; } = (1, 1);
    public (int R, int C) Anchor { get; private set; } = (1, 1);

    double _zoom = 1;
    public double Zoom
    {
        get => _zoom;
        set { _zoom = Math.Clamp(value, 0.5, 2.5); PositionEditor(); InvalidateVisual(); ScrollChanged?.Invoke(); }
    }

    /// <summary>Vor jeder Änderung (für „Rückgängig“)</summary>
    public event Action? Changing;
    /// <summary>Nach jeder Änderung (neu berechnen, „geändert“ markieren)</summary>
    public event Action? Changed;
    public event Action? SelectionChanged;
    public event Action? ScrollChanged;
    /// <summary>Text im Zelleditor hat sich geändert (für die Bearbeitungsleiste)</summary>
    public event Action<string>? EditTextChanged;

    /// <summary>Die Bearbeitungsleiste: Klicks auf Zellen fügen dort Bezüge ein, wenn sie eine Formel enthält.</summary>
    public TextBox? FormulaBar { get; set; }

    public int SelTop => Math.Min(Active.R, Anchor.R);
    public int SelBottom => Math.Max(Active.R, Anchor.R);
    public int SelLeft => Math.Min(Active.C, Anchor.C);
    public int SelRight => Math.Max(Active.C, Anchor.C);
    public bool IsSingleCell => SelTop == SelBottom && SelLeft == SelRight;
    public bool WholeColumns => SelTop == 1 && SelBottom == MaxRow;
    public bool WholeRows => SelLeft == 1 && SelRight == MaxCol;

    public string SelectionAddress => IsSingleCell
        ? CellText.ColName(Active.C) + Active.R
        : $"{CellText.ColName(SelLeft)}{SelTop}:{CellText.ColName(SelRight)}{SelBottom}";

    public SheetGrid()
    {
        Focusable = true;
        FocusVisualStyle = null;
        ClipToBounds = true;
        Background = Brushes.White;
        SnapsToDevicePixels = true;
        _editor = new TextBox
        {
            Visibility = Visibility.Collapsed, BorderThickness = new Thickness(2), BorderBrush = AccentB, Padding = new Thickness(1, 0, 1, 0),
            AcceptsReturn = false, AcceptsTab = false, Template = PlainTextBoxTemplate(), Background = Brushes.White,
            VerticalContentAlignment = VerticalAlignment.Center
        };
        _editor.PreviewKeyDown += Editor_PreviewKeyDown;
        _editor.TextChanged += (_, _) => { if (_editing) { EditTextChanged?.Invoke(_editor.Text); FitEditor(); } };
        _editor.LostKeyboardFocus += (_, e) =>
        {
            // Fokus wandert in die Bearbeitungsleiste oder ein Menü? Dann nicht übernehmen.
            if (_editing && !ReferenceEquals(e.NewFocus, FormulaBar) && e.NewFocus is not System.Windows.Controls.ContextMenu && e.NewFocus is not MenuItem && !IsKeyboardFocusWithin)
                CommitEdit(0, 0);
        };
        Children.Add(_editor);
    }

    static ControlTemplate PlainTextBoxTemplate()
    {
        var t = new ControlTemplate(typeof(TextBox));
        var bd = new FrameworkElementFactory(typeof(Border));
        bd.SetBinding(Border.BackgroundProperty, new System.Windows.Data.Binding("Background") { RelativeSource = System.Windows.Data.RelativeSource.TemplatedParent });
        bd.SetBinding(Border.BorderBrushProperty, new System.Windows.Data.Binding("BorderBrush") { RelativeSource = System.Windows.Data.RelativeSource.TemplatedParent });
        bd.SetBinding(Border.BorderThicknessProperty, new System.Windows.Data.Binding("BorderThickness") { RelativeSource = System.Windows.Data.RelativeSource.TemplatedParent });
        var host = new FrameworkElementFactory(typeof(ScrollViewer)) { Name = "PART_ContentHost" };
        host.SetValue(ScrollViewer.HorizontalScrollBarVisibilityProperty, ScrollBarVisibility.Hidden);
        host.SetValue(ScrollViewer.VerticalScrollBarVisibilityProperty, ScrollBarVisibility.Hidden);
        host.SetValue(VerticalAlignmentProperty, VerticalAlignment.Center);
        bd.AppendChild(host);
        t.VisualTree = bd;
        return t;
    }

    // ================================================================ Größen

    readonly Dictionary<int, double> _colW = new(), _rowH = new();

    public void ResetSizes() { _colW.Clear(); _rowH.Clear(); }

    public static double WidthToPx(double w) => w <= 0 ? 0 : Math.Round(w * 7 + 5);
    public static double PxToWidth(double px) => Math.Max(0, (px - 5) / 7);

    public double ColW(int c)
    {
        if (_ws == null) return 64;
        if (_colW.TryGetValue(c, out var w)) return w;
        try
        {
            var col = _ws.Column(c);
            w = col.IsHidden ? 0 : WidthToPx(col.Width);
        }
        catch { w = 64; }
        return _colW[c] = w;
    }

    public double RowH(int r)
    {
        if (_ws == null) return 20;
        if (_rowH.TryGetValue(r, out var h)) return h;
        try
        {
            var row = _ws.Row(r);
            h = row.IsHidden ? 0 : Math.Round(row.Height * 96 / 72);
        }
        catch { h = 20; }
        return _rowH[r] = h;
    }

    double ViewW => ActualWidth / _zoom;
    double ViewH => ActualHeight / _zoom;

    /// <summary>X-Position (logisch) der linken Kante einer Spalte; auch links außerhalb der Ansicht.</summary>
    public double ColX(int c)
    {
        double x = RowHeadW;
        if (c >= LeftCol) for (var i = LeftCol; i < c; i++) x += ColW(i);
        else for (var i = c; i < LeftCol; i++) x -= ColW(i);
        return x;
    }

    public double RowY(int r)
    {
        double y = ColHeadH;
        if (r >= TopRow) for (var i = TopRow; i < r; i++) y += RowH(i);
        else for (var i = r; i < TopRow; i++) y -= RowH(i);
        return y;
    }

    public int VisibleRows
    {
        get
        {
            double y = ColHeadH; var n = 0;
            for (var r = TopRow; r <= MaxRow && y < ViewH; r++) { y += RowH(r); n++; }
            return Math.Max(1, n - 1);
        }
    }

    public int VisibleCols
    {
        get
        {
            double x = RowHeadW; var n = 0;
            for (var c = LeftCol; c <= MaxCol && x < ViewW; c++) { x += ColW(c); n++; }
            return Math.Max(1, n - 1);
        }
    }

    int LastVisibleRow()
    {
        double y = ColHeadH; var r = TopRow;
        while (r < MaxRow && y + RowH(r) < ViewH) { y += RowH(r); r++; }
        return r;
    }

    int LastVisibleCol()
    {
        double x = RowHeadW; var c = LeftCol;
        while (c < MaxCol && x + ColW(c) < ViewW) { x += ColW(c); c++; }
        return c;
    }

    public void ScrollTo(int topRow, int leftCol)
    {
        topRow = Math.Clamp(topRow, 1, MaxRow);
        leftCol = Math.Clamp(leftCol, 1, MaxCol);
        if (topRow == TopRow && leftCol == LeftCol) return;
        TopRow = topRow; LeftCol = leftCol;
        PositionEditor();
        InvalidateVisual();
        ScrollChanged?.Invoke();
    }

    public void EnsureVisible(int r, int c)
    {
        int top = TopRow, left = LeftCol;
        if (r < top) top = r;
        else
        {
            // so weit nach unten, bis Zeile r ganz sichtbar ist
            while (top < r)
            {
                double y = ColHeadH;
                for (var i = top; i <= r; i++) y += RowH(i);
                if (y <= ViewH) break;
                top++;
            }
        }
        if (c < left) left = c;
        else
        {
            while (left < c)
            {
                double x = RowHeadW;
                for (var i = left; i <= c; i++) x += ColW(i);
                if (x <= ViewW) break;
                left++;
            }
        }
        ScrollTo(top, left);
    }

    // ================================================================ Zeichnen

    readonly Dictionary<(string, bool, bool), Typeface> _faces = new();

    Typeface Face(string name, bool bold, bool italic)
    {
        var key = (name, bold, italic);
        if (!_faces.TryGetValue(key, out var tf))
        {
            tf = new Typeface(new FontFamily(string.IsNullOrWhiteSpace(name) ? "Calibri" : name + ", Calibri, Segoe UI"),
                italic ? FontStyles.Italic : FontStyles.Normal, bold ? FontWeights.Bold : FontWeights.Normal, FontStretches.Normal);
            _faces[key] = tf;
        }
        return tf;
    }

    double Dpi => VisualTreeHelper.GetDpi(this).PixelsPerDip;

    FormattedText Text(string s, Typeface tf, double sizePt, Brush brush) =>
        new(s, De, FlowDirection.LeftToRight, tf, Math.Max(1, sizePt * 96 / 72), brush, Dpi);

    sealed class Merge { public int R1, C1, R2, C2; }

    List<Merge> VisibleMerges(int r1, int c1, int r2, int c2)
    {
        var list = new List<Merge>();
        if (_ws == null) return list;
        try
        {
            foreach (var m in _ws.MergedRanges)
            {
                var a = m.RangeAddress;
                int mr1 = a.FirstAddress.RowNumber, mc1 = a.FirstAddress.ColumnNumber, mr2 = a.LastAddress.RowNumber, mc2 = a.LastAddress.ColumnNumber;
                if (mr2 < r1 || mr1 > r2 || mc2 < c1 || mc1 > c2) continue;
                list.Add(new Merge { R1 = mr1, C1 = mc1, R2 = mr2, C2 = mc2 });
            }
        }
        catch { }
        return list;
    }

    Rect CellRect(int r, int c, List<Merge>? merges = null)
    {
        var m = merges?.FirstOrDefault(x => r >= x.R1 && r <= x.R2 && c >= x.C1 && c <= x.C2);
        if (m != null)
        {
            var x1 = ColX(m.C1); var y1 = RowY(m.R1);
            return new Rect(x1, y1, Math.Max(0, ColX(m.C2 + 1) - x1), Math.Max(0, RowY(m.R2 + 1) - y1));
        }
        return new Rect(ColX(c), RowY(r), ColW(c), RowH(r));
    }

    protected override void OnRender(DrawingContext dc)
    {
        dc.DrawRectangle(Brushes.White, null, new Rect(0, 0, ActualWidth, ActualHeight));
        if (_ws == null) return;
        dc.PushTransform(new ScaleTransform(_zoom, _zoom));

        var vw = ViewW; var vh = ViewH;
        int r2 = LastVisibleRow(), c2 = LastVisibleCol();
        int r1 = TopRow, c1 = LeftCol;

        // Spalten-/Zeilenpositionen
        var xs = new Dictionary<int, double>(); double x = RowHeadW;
        for (var c = c1; c <= c2; c++) { xs[c] = x; x += ColW(c); }
        var ys = new Dictionary<int, double>(); double y = ColHeadH;
        for (var r = r1; r <= r2; r++) { ys[r] = y; y += RowH(r); }
        var right = Math.Min(vw, x); var bottom = Math.Min(vh, y);

        // 1) Gitternetz
        for (var c = c1; c <= c2 + 1; c++)
        {
            var gx = (c <= c2 ? xs[c] : x) + 0.5;
            dc.DrawLine(GridPen, new Point(gx, ColHeadH), new Point(gx, bottom));
        }
        for (var r = r1; r <= r2 + 1; r++)
        {
            var gy = (r <= r2 ? ys[r] : y) + 0.5;
            dc.DrawLine(GridPen, new Point(RowHeadW, gy), new Point(right, gy));
        }

        // 2) Zellen mit Inhalt oder Format
        var merges = VisibleMerges(r1, c1, r2, c2);
        var cells = new List<IXLCell>();
        var filled = new HashSet<(int, int)>();
        try
        {
            foreach (var cell in _ws.Range(r1, c1, r2, c2).CellsUsed(XLCellsUsedOptions.All))
            {
                cells.Add(cell);
                if (!cell.IsEmpty()) filled.Add((cell.Address.RowNumber, cell.Address.ColumnNumber));
            }
            // Verbundene Zellen, die links/oberhalb der Ansicht beginnen
            foreach (var m in merges)
                if (m.R1 < r1 || m.C1 < c1)
                {
                    var tl = _ws.Cell(m.R1, m.C1);
                    if (!cells.Any(cc => cc.Address.RowNumber == m.R1 && cc.Address.ColumnNumber == m.C1)) cells.Add(tl);
                }
        }
        catch { }

        dc.PushClip(new RectangleGeometry(new Rect(RowHeadW, ColHeadH, Math.Max(0, vw - RowHeadW), Math.Max(0, vh - ColHeadH))));

        // Hintergründe
        foreach (var cell in cells)
        {
            int r = cell.Address.RowNumber, c = cell.Address.ColumnNumber;
            var m = merges.FirstOrDefault(q => q.R1 == r && q.C1 == c);
            if (merges.Any(q => r >= q.R1 && r <= q.R2 && c >= q.C1 && c <= q.C2 && !(q.R1 == r && q.C1 == c))) continue;
            var rect = CellRect(r, c, merges);
            var fill = cell.Style.Fill;
            if (fill.PatternType != XLFillPatternValues.None)
            {
                var col = XlColors.ToWpf(fill.PatternType == XLFillPatternValues.Solid ? fill.BackgroundColor : fill.PatternColor, Colors.White);
                if (fill.PatternType == XLFillPatternValues.Solid) col = XlColors.ToWpf(fill.BackgroundColor, Colors.White);
                dc.DrawRectangle(new SolidColorBrush(col), null, rect);
            }
            else if (m != null)
                dc.DrawRectangle(Brushes.White, null, new Rect(rect.X + 1, rect.Y + 1, Math.Max(0, rect.Width - 1), Math.Max(0, rect.Height - 1)));
        }

        // Texte
        foreach (var cell in cells)
        {
            int r = cell.Address.RowNumber, c = cell.Address.ColumnNumber;
            if (merges.Any(q => r >= q.R1 && r <= q.R2 && c >= q.C1 && c <= q.C2 && !(q.R1 == r && q.C1 == c))) continue;
            if (_editing && r == Active.R && c == Active.C) continue;
            DrawCellText(dc, cell, r, c, CellRect(r, c, merges), filled, merges.Any(q => q.R1 == r && q.C1 == c), c2);
        }

        // Rahmenlinien
        foreach (var cell in cells)
        {
            var b = cell.Style.Border;
            if (b.LeftBorder == XLBorderStyleValues.None && b.RightBorder == XLBorderStyleValues.None &&
                b.TopBorder == XLBorderStyleValues.None && b.BottomBorder == XLBorderStyleValues.None) continue;
            var rect = CellRect(cell.Address.RowNumber, cell.Address.ColumnNumber, merges);
            DrawBorder(dc, b.TopBorder, b.TopBorderColor, rect.TopLeft, rect.TopRight);
            DrawBorder(dc, b.BottomBorder, b.BottomBorderColor, rect.BottomLeft, rect.BottomRight);
            DrawBorder(dc, b.LeftBorder, b.LeftBorderColor, rect.TopLeft, rect.BottomLeft);
            DrawBorder(dc, b.RightBorder, b.RightBorderColor, rect.TopRight, rect.BottomRight);
        }

        // 3) Auswahl
        DrawSelection(dc, merges);
        dc.Pop(); // Clip

        // 4) Kopfzeilen
        dc.DrawRectangle(HeadBg, null, new Rect(0, 0, vw, ColHeadH));
        dc.DrawRectangle(HeadBg, null, new Rect(0, 0, RowHeadW, vh));
        var headTf = Face("Segoe UI", false, false);
        var headTfB = Face("Segoe UI", true, false);
        for (var c = c1; c <= c2; c++)
        {
            var w = ColW(c); if (w <= 0) continue;
            var sel = c >= SelLeft && c <= SelRight;
            if (sel) dc.DrawRectangle(HeadSel, null, new Rect(xs[c], 0, w, ColHeadH));
            var ft = Text(CellText.ColName(c), sel ? headTfB : headTf, 9, sel ? AccentDarkBrush : HeadText);
            if (ft.Width < w) dc.DrawText(ft, new Point(xs[c] + (w - ft.Width) / 2, (ColHeadH - ft.Height) / 2));
            dc.DrawLine(HeadPen, new Point(xs[c] + w + 0.5, 0), new Point(xs[c] + w + 0.5, ColHeadH));
        }
        for (var r = r1; r <= r2; r++)
        {
            var h = RowH(r); if (h <= 0) continue;
            var sel = r >= SelTop && r <= SelBottom;
            if (sel) dc.DrawRectangle(HeadSel, null, new Rect(0, ys[r], RowHeadW, h));
            var ft = Text(r.ToString(De), sel ? headTfB : headTf, 9, sel ? AccentDarkBrush : HeadText);
            if (ft.Height < h + 2) dc.DrawText(ft, new Point((RowHeadW - ft.Width) / 2, ys[r] + (h - ft.Height) / 2));
            dc.DrawLine(HeadPen, new Point(0, ys[r] + h + 0.5), new Point(RowHeadW, ys[r] + h + 0.5));
        }
        dc.DrawLine(HeadPen, new Point(0, ColHeadH - 0.5), new Point(vw, ColHeadH - 0.5));
        dc.DrawLine(HeadPen, new Point(RowHeadW - 0.5, 0), new Point(RowHeadW - 0.5, vh));
        // Ecke oben links: „alles markieren“
        dc.DrawRectangle(HeadBg, null, new Rect(0, 0, RowHeadW - 1, ColHeadH - 1));
        var tri = new StreamGeometry();
        using (var g = tri.Open())
        {
            g.BeginFigure(new Point(RowHeadW - 6, ColHeadH - 16), true, true);
            g.LineTo(new Point(RowHeadW - 6, ColHeadH - 6), true, false);
            g.LineTo(new Point(RowHeadW - 16, ColHeadH - 6), true, false);
        }
        dc.DrawGeometry(HeadPen.Brush, null, tri);

        dc.Pop(); // Zoom
    }

    static readonly Brush AccentDarkBrush = Freeze(new SolidColorBrush(Color.FromRgb(0x13, 0x8A, 0x9C)));

    void DrawCellText(DrawingContext dc, IXLCell cell, int r, int c, Rect rect, HashSet<(int, int)> filled, bool merged, int lastCol)
    {
        var s = CellText.Display(cell, out var isNumber);
        if (s.Length == 0 || rect.Width <= 2 || rect.Height <= 2) return;
        var st = cell.Style;
        var font = st.Font;
        var brush = new SolidColorBrush(XlColors.ToWpf(font.FontColor, Colors.Black));
        var ft = Text(s, Face(font.FontName, font.Bold, font.Italic), font.FontSize <= 0 ? 11 : font.FontSize, brush);
        if (font.Underline != XLFontUnderlineValues.None) ft.SetTextDecorations(TextDecorations.Underline);
        if (font.Strikethrough) ft.SetTextDecorations(TextDecorations.Strikethrough);

        var al = st.Alignment;
        var wrap = al.WrapText;
        var h = al.Horizontal;
        bool isBool = cell.Value.Type == XLDataType.Boolean, isError = cell.Value.Type == XLDataType.Error;
        if (h == XLAlignmentHorizontalValues.General)
            h = isNumber ? XLAlignmentHorizontalValues.Right : (isBool || isError) ? XLAlignmentHorizontalValues.Center : XLAlignmentHorizontalValues.Left;
        var pad = 3.0;
        var indent = al.Indent * 9;

        var clip = rect;
        if (wrap)
        {
            ft.MaxTextWidth = Math.Max(1, rect.Width - 2 * pad);
            ft.Trimming = TextTrimming.None;
        }
        else if (isNumber && ft.Width > rect.Width - 2 * pad)
        {
            // Zahl passt nicht: wie Excel Rauten zeigen
            var n = Math.Max(1, (int)((rect.Width - 2 * pad) / 7));
            ft = Text(new string('#', n), Face(font.FontName, false, false), font.FontSize <= 0 ? 11 : font.FontSize, brush);
        }
        else if (!merged && h == XLAlignmentHorizontalValues.Left && ft.Width > rect.Width - 2 * pad)
        {
            // Text läuft in leere Nachbarzellen hinein
            var extra = 0.0;
            for (var k = c + 1; k <= lastCol + 1 && ft.Width > rect.Width + extra - 2 * pad; k++)
            {
                if (filled.Contains((r, k))) break;
                extra += ColW(k);
            }
            clip = new Rect(rect.X, rect.Y, rect.Width + extra, rect.Height);
        }

        double tx = h switch
        {
            XLAlignmentHorizontalValues.Right => rect.Right - pad - ft.Width - indent,
            XLAlignmentHorizontalValues.Center or XLAlignmentHorizontalValues.CenterContinuous => rect.X + (rect.Width - ft.Width) / 2,
            _ => rect.X + pad + indent
        };
        if (wrap) ft.TextAlignment = h switch
        {
            XLAlignmentHorizontalValues.Right => TextAlignment.Right,
            XLAlignmentHorizontalValues.Center => TextAlignment.Center,
            _ => TextAlignment.Left
        };
        if (wrap) tx = rect.X + pad;
        double ty = al.Vertical switch
        {
            XLAlignmentVerticalValues.Top => rect.Y + 1,
            XLAlignmentVerticalValues.Center => rect.Y + (rect.Height - ft.Height) / 2,
            _ => rect.Bottom - ft.Height - 1
        };
        if (ty < rect.Y && !wrap) ty = rect.Y + (rect.Height - ft.Height) / 2;

        dc.PushClip(new RectangleGeometry(clip));
        dc.DrawText(ft, new Point(tx, ty));
        dc.Pop();
    }

    static void DrawBorder(DrawingContext dc, XLBorderStyleValues style, XLColor color, Point a, Point b)
    {
        if (style == XLBorderStyleValues.None) return;
        var w = style switch
        {
            XLBorderStyleValues.Medium or XLBorderStyleValues.MediumDashed or XLBorderStyleValues.MediumDashDot => 2.0,
            XLBorderStyleValues.Thick or XLBorderStyleValues.Double => 3.0,
            _ => 1.0
        };
        var pen = new Pen(new SolidColorBrush(XlColors.ToWpf(color, Colors.Black)), w);
        if (style is XLBorderStyleValues.Dotted or XLBorderStyleValues.Hair) pen.DashStyle = DashStyles.Dot;
        else if (style.ToString().Contains("Dash")) pen.DashStyle = DashStyles.Dash;
        var off = w % 2 == 1 ? 0.5 : 0;
        dc.DrawLine(pen, new Point(a.X + off, a.Y + off), new Point(b.X + off, b.Y + off));
    }

    void DrawSelection(DrawingContext dc, List<Merge> merges)
    {
        int r1 = Math.Max(SelTop, TopRow), c1 = Math.Max(SelLeft, LeftCol);
        int r2 = Math.Min(SelBottom, LastVisibleRow() + 1), c2 = Math.Min(SelRight, LastVisibleCol() + 1);
        if (r1 > r2 || c1 > c2) { DrawFillPreview(dc); return; }
        var x1 = SelLeft < LeftCol ? RowHeadW - 3 : ColX(SelLeft);
        var y1 = SelTop < TopRow ? ColHeadH - 3 : RowY(SelTop);
        var x2 = ColX(c2 + 1); var y2 = RowY(r2 + 1);
        // Auswahl um verbundene Zellen erweitern
        foreach (var m in merges)
            if (m.R1 <= SelBottom && m.R2 >= SelTop && m.C1 <= SelRight && m.C2 >= SelLeft)
            {
                x1 = Math.Min(x1, ColX(m.C1)); y1 = Math.Min(y1, RowY(m.R1));
                x2 = Math.Max(x2, ColX(m.C2 + 1)); y2 = Math.Max(y2, RowY(m.R2 + 1));
            }
        var sel = new Rect(new Point(x1, y1), new Point(x2, y2));
        if (!IsSingleCell)
        {
            var geo = new GeometryGroup { FillRule = FillRule.EvenOdd };
            geo.Children.Add(new RectangleGeometry(sel));
            geo.Children.Add(new RectangleGeometry(CellRect(Active.R, Active.C, merges)));
            dc.DrawGeometry(SelFill, null, geo);
        }
        dc.DrawRectangle(null, SelPen, new Rect(sel.X + 0.5, sel.Y + 0.5, Math.Max(0, sel.Width - 1), Math.Max(0, sel.Height - 1)));
        // Ausfüllkästchen
        if (!_editing && !WholeColumns && !WholeRows)
        {
            _fillHandle = new Rect(sel.Right - 4, sel.Bottom - 4, 7, 7);
            dc.DrawRectangle(Brushes.White, null, new Rect(_fillHandle.X - 1, _fillHandle.Y - 1, 9, 9));
            dc.DrawRectangle(AccentDarkBrush, null, _fillHandle);
        }
        else _fillHandle = Rect.Empty;
        DrawFillPreview(dc);
    }

    void DrawFillPreview(DrawingContext dc)
    {
        if (_drag != DragMode.Fill || _fillTarget == null) return;
        var (r1, c1, r2, c2) = _fillTarget.Value;
        var rect = new Rect(new Point(ColX(c1), RowY(r1)), new Point(ColX(c2 + 1), RowY(r2 + 1)));
        dc.DrawRectangle(null, FillDragPen, rect);
    }

    Rect _fillHandle = Rect.Empty;

    // ================================================================ Treffer

    enum Hit { None, Cell, ColHead, RowHead, Corner, ColResize, RowResize, FillHandle }

    (Hit hit, int r, int c) HitTest(Point p)
    {
        if (_fillHandle != Rect.Empty && new Rect(_fillHandle.X - 3, _fillHandle.Y - 3, _fillHandle.Width + 6, _fillHandle.Height + 6).Contains(p))
            return (Hit.FillHandle, SelBottom, SelRight);
        if (p.X < RowHeadW && p.Y < ColHeadH) return (Hit.Corner, 0, 0);

        int col = 0, row = 0;
        if (p.X >= RowHeadW)
        {
            double x = RowHeadW;
            for (var c = LeftCol; c <= MaxCol; c++)
            {
                var w = ColW(c);
                if (p.Y < ColHeadH && Math.Abs(p.X - (x + w)) <= ResizeGrip && w > 0) return (Hit.ColResize, 0, c);
                if (p.X < x + w) { col = c; break; }
                x += w;
                if (x > ViewW + 2000) break;
            }
        }
        if (p.Y >= ColHeadH)
        {
            double y = ColHeadH;
            for (var r = TopRow; r <= MaxRow; r++)
            {
                var h = RowH(r);
                if (p.X < RowHeadW && Math.Abs(p.Y - (y + h)) <= ResizeGrip / 1.5 && h > 0) return (Hit.RowResize, r, 0);
                if (p.Y < y + h) { row = r; break; }
                y += h;
                if (y > ViewH + 2000) break;
            }
        }
        if (p.Y < ColHeadH) return col > 0 ? (Hit.ColHead, 0, col) : (Hit.None, 0, 0);
        if (p.X < RowHeadW) return row > 0 ? (Hit.RowHead, row, 0) : (Hit.None, 0, 0);
        if (row == 0 || col == 0) return (Hit.None, 0, 0);
        return (Hit.Cell, row, col);
    }

    /// <summary>Zelle unter dem Mauszeiger, auch beim Ziehen über den Rand hinaus.</summary>
    (int r, int c) CellAt(Point p)
    {
        int col = LeftCol, row = TopRow;
        double x = RowHeadW;
        if (p.X < RowHeadW) col = Math.Max(1, LeftCol - 1);
        else for (var c = LeftCol; c <= MaxCol; c++) { col = c; x += ColW(c); if (p.X < x) break; }
        double y = ColHeadH;
        if (p.Y < ColHeadH) row = Math.Max(1, TopRow - 1);
        else for (var r = TopRow; r <= MaxRow; r++) { row = r; y += RowH(r); if (p.Y < y) break; }
        return (row, col);
    }

    // ================================================================ Maus

    enum DragMode { None, Select, Cols, Rows, ColResize, RowResize, Fill, Reference }
    DragMode _drag;
    int _resizeIndex;
    double _resizeStart, _resizeOrig;
    (int r1, int c1, int r2, int c2)? _fillTarget;
    int _refStart, _refLen;
    (int r, int c) _refAnchor;
    TextBox? _refBox;

    protected override void OnMouseDown(MouseButtonEventArgs e)
    {
        base.OnMouseDown(e);
        if (_ws == null) return;
        var p = Logical(e.GetPosition(this));
        var (hit, r, c) = HitTest(p);

        if (e.ChangedButton == MouseButton.Right)
        {
            // Rechtsklick außerhalb der Auswahl wählt die Zelle aus
            if (hit == Hit.Cell && !(r >= SelTop && r <= SelBottom && c >= SelLeft && c <= SelRight))
            {
                CommitEdit(0, 0);
                Select(r, c, r, c);
            }
            else if (hit == Hit.ColHead && !(c >= SelLeft && c <= SelRight && WholeColumns)) Select(1, c, MaxRow, c);
            else if (hit == Hit.RowHead && !(r >= SelTop && r <= SelBottom && WholeRows)) Select(r, 1, r, MaxCol);
            Focus();
            return;
        }
        if (e.ChangedButton != MouseButton.Left) return;

        // Formel wird gerade getippt? Dann Zellbezug einfügen statt Auswahl ändern.
        var refBox = FormulaTarget();
        if (refBox != null && hit == Hit.Cell)
        {
            _refBox = refBox;
            _refAnchor = (r, c);
            InsertReference(r, c, r, c, true);
            _drag = DragMode.Reference;
            CaptureMouse();
            e.Handled = true;
            return;
        }

        if (e.ClickCount == 2)
        {
            if (hit == Hit.ColResize) { AutoFitColumn(_resizeIndex = c); return; }
            if (hit == Hit.Cell) { BeginEdit(null, caretMode: true); e.Handled = true; return; }
        }

        if (_editing) CommitEdit(0, 0);
        Focus();
        var shift = Keyboard.Modifiers.HasFlag(ModifierKeys.Shift);

        switch (hit)
        {
            case Hit.Cell:
                if (shift) SetActive(r, c, extend: true);
                else Select(r, c, r, c);
                _drag = DragMode.Select;
                break;
            case Hit.ColHead:
                if (shift) Select(1, Anchor.C, MaxRow, c, keepActive: true);
                else Select(1, c, MaxRow, c);
                _drag = DragMode.Cols;
                break;
            case Hit.RowHead:
                if (shift) Select(Anchor.R, 1, r, MaxCol, keepActive: true);
                else Select(r, 1, r, MaxCol);
                _drag = DragMode.Rows;
                break;
            case Hit.Corner:
                Select(1, 1, MaxRow, MaxCol);
                break;
            case Hit.ColResize:
                _drag = DragMode.ColResize; _resizeIndex = c; _resizeStart = p.X; _resizeOrig = ColW(c);
                break;
            case Hit.RowResize:
                _drag = DragMode.RowResize; _resizeIndex = r; _resizeStart = p.Y; _resizeOrig = RowH(r);
                break;
            case Hit.FillHandle:
                _drag = DragMode.Fill; _fillTarget = null;
                break;
        }
        if (_drag != DragMode.None) CaptureMouse();
        e.Handled = true;
    }

    Point Logical(Point p) => new(p.X / _zoom, p.Y / _zoom);

    protected override void OnMouseMove(MouseEventArgs e)
    {
        base.OnMouseMove(e);
        if (_ws == null) return;
        var p = Logical(e.GetPosition(this));

        if (_drag == DragMode.None)
        {
            var (hit, _, _) = HitTest(p);
            Cursor = hit switch
            {
                Hit.ColResize => Cursors.SizeWE,
                Hit.RowResize => Cursors.SizeNS,
                Hit.FillHandle => Cursors.Cross,
                Hit.ColHead => Cursors.Arrow,
                Hit.RowHead => Cursors.Arrow,
                _ => null
            };
            return;
        }
        if (e.LeftButton != MouseButtonState.Pressed) { EndDrag(); return; }

        // Am Rand automatisch weiterrollen
        if (p.Y > ViewH - 4 && _drag is DragMode.Select or DragMode.Rows or DragMode.Fill or DragMode.Reference) ScrollTo(TopRow + 1, LeftCol);
        if (p.Y < ColHeadH && TopRow > 1 && _drag is DragMode.Select or DragMode.Rows or DragMode.Fill or DragMode.Reference) ScrollTo(TopRow - 1, LeftCol);
        if (p.X > ViewW - 4 && _drag is DragMode.Select or DragMode.Cols or DragMode.Fill or DragMode.Reference) ScrollTo(TopRow, LeftCol + 1);
        if (p.X < RowHeadW && LeftCol > 1 && _drag is DragMode.Select or DragMode.Cols or DragMode.Fill or DragMode.Reference) ScrollTo(TopRow, LeftCol - 1);

        var (r, c) = CellAt(p);
        switch (_drag)
        {
            case DragMode.Select:
                if ((r, c) != Active) SetActive(r, c, extend: true, scroll: false);
                break;
            case DragMode.Cols:
                Select(1, Anchor.C, MaxRow, c, keepActive: true);
                break;
            case DragMode.Rows:
                Select(Anchor.R, 1, r, MaxCol, keepActive: true);
                break;
            case DragMode.ColResize:
                _colW[_resizeIndex] = Math.Max(0, _resizeOrig + p.X - _resizeStart);
                InvalidateVisual();
                break;
            case DragMode.RowResize:
                _rowH[_resizeIndex] = Math.Max(0, _resizeOrig + p.Y - _resizeStart);
                InvalidateVisual();
                break;
            case DragMode.Fill:
                // nur in eine Richtung ausfüllen: die mit dem größeren Abstand
                int dr = r > SelBottom ? r - SelBottom : r < SelTop ? r - SelTop : 0;
                int dc = c > SelRight ? c - SelRight : c < SelLeft ? c - SelLeft : 0;
                if (dr == 0 && dc == 0) _fillTarget = null;
                else if (Math.Abs(dr) >= Math.Abs(dc))
                    _fillTarget = dr > 0 ? (SelTop, SelLeft, r, SelRight) : (r, SelLeft, SelBottom, SelRight);
                else
                    _fillTarget = dc > 0 ? (SelTop, SelLeft, SelBottom, c) : (SelTop, c, SelBottom, SelRight);
                InvalidateVisual();
                break;
            case DragMode.Reference:
                InsertReference(Math.Min(_refAnchor.r, r), Math.Min(_refAnchor.c, c), Math.Max(_refAnchor.r, r), Math.Max(_refAnchor.c, c), false);
                break;
        }
    }

    protected override void OnMouseUp(MouseButtonEventArgs e)
    {
        base.OnMouseUp(e);
        EndDrag();
    }

    void EndDrag()
    {
        var mode = _drag;
        _drag = DragMode.None;
        if (IsMouseCaptured) ReleaseMouseCapture();
        if (_ws == null) return;
        switch (mode)
        {
            case DragMode.ColResize:
            {
                var px = _colW[_resizeIndex];
                Changing?.Invoke();
                var cols = WholeColumns && _resizeIndex >= SelLeft && _resizeIndex <= SelRight
                    ? Enumerable.Range(SelLeft, SelRight - SelLeft + 1) : new[] { _resizeIndex };
                foreach (var c in cols)
                {
                    if (px <= 0) _ws.Column(c).Hide();
                    else { _ws.Column(c).Unhide(); _ws.Column(c).Width = PxToWidth(px); }
                    _colW.Remove(c);
                }
                Changed?.Invoke();
                break;
            }
            case DragMode.RowResize:
            {
                var px = _rowH[_resizeIndex];
                Changing?.Invoke();
                var rows = WholeRows && _resizeIndex >= SelTop && _resizeIndex <= SelBottom
                    ? Enumerable.Range(SelTop, SelBottom - SelTop + 1) : new[] { _resizeIndex };
                foreach (var r in rows)
                {
                    if (px <= 0) _ws.Row(r).Hide();
                    else { _ws.Row(r).Unhide(); _ws.Row(r).Height = px * 72 / 96; }
                    _rowH.Remove(r);
                }
                Changed?.Invoke();
                break;
            }
            case DragMode.Fill:
                if (_fillTarget is { } t)
                {
                    FillRange(SelTop, SelLeft, SelBottom, SelRight, t.r1, t.c1, t.r2, t.c2);
                    Select(t.r1, t.c1, t.r2, t.c2, keepActive: true);
                }
                _fillTarget = null;
                InvalidateVisual();
                break;
        }
    }

    protected override void OnMouseWheel(MouseWheelEventArgs e)
    {
        base.OnMouseWheel(e);
        if (Keyboard.Modifiers.HasFlag(ModifierKeys.Control))
        {
            Zoom = Math.Round((Zoom + (e.Delta > 0 ? 0.1 : -0.1)) * 10) / 10;
        }
        else if (Keyboard.Modifiers.HasFlag(ModifierKeys.Shift))
            ScrollTo(TopRow, Math.Max(1, LeftCol + (e.Delta > 0 ? -3 : 3)));
        else
            ScrollTo(Math.Max(1, TopRow + (e.Delta > 0 ? -3 : 3)), LeftCol);
        e.Handled = true;
    }

    protected override void OnRenderSizeChanged(SizeChangedInfo sizeInfo)
    {
        base.OnRenderSizeChanged(sizeInfo);
        ScrollChanged?.Invoke();
    }

    // ================================================================ Auswahl

    public void Select(int r1, int c1, int r2, int c2, bool keepActive = false)
    {
        r1 = Math.Clamp(r1, 1, MaxRow); r2 = Math.Clamp(r2, 1, MaxRow);
        c1 = Math.Clamp(c1, 1, MaxCol); c2 = Math.Clamp(c2, 1, MaxCol);
        if (keepActive)
        {
            // Anker bleibt, aktive Zelle = andere Ecke
            Anchor = (r1 == Anchor.R || r2 == Anchor.R ? Anchor.R : r1, c1 == Anchor.C || c2 == Anchor.C ? Anchor.C : c1);
            Anchor = (Math.Clamp(Anchor.R, Math.Min(r1, r2), Math.Max(r1, r2)), Math.Clamp(Anchor.C, Math.Min(c1, c2), Math.Max(c1, c2)));
            Active = (Anchor.R == r1 ? r2 : r1, Anchor.C == c1 ? c2 : c1);
            // Aktive Zelle für Eingaben: oben links der Auswahl, außer beim Erweitern
        }
        else
        {
            Anchor = (r1, c1);
            Active = (r2, c2);
            if (r1 != r2 || c1 != c2) { Anchor = (r2, c2); Active = (r1, c1); }
        }
        OnSelection();
    }

    void SetActive(int r, int c, bool extend, bool scroll = true)
    {
        r = Math.Clamp(r, 1, MaxRow);
        c = Math.Clamp(c, 1, MaxCol);
        if (extend) Active = (r, c);
        else Anchor = Active = (r, c);
        if (scroll) EnsureVisible(r, c);
        OnSelection();
    }

    void OnSelection()
    {
        InvalidateVisual();
        SelectionChanged?.Invoke();
    }

    /// <summary>Auswahl als Bereich, auf die genutzte Fläche begrenzt (ganze Spalten/Zeilen).</summary>
    public IXLRange? SelectedRange(bool clampToUsed = true)
    {
        if (_ws == null) return null;
        int r1 = SelTop, r2 = SelBottom, c1 = SelLeft, c2 = SelRight;
        if (clampToUsed && (WholeColumns || WholeRows))
        {
            var last = _ws.LastCellUsed(XLCellsUsedOptions.All);
            var lr = last?.Address.RowNumber ?? 1; var lc = last?.Address.ColumnNumber ?? 1;
            if (WholeColumns) r2 = Math.Max(1, lr);
            if (WholeRows) c2 = Math.Max(1, lc);
        }
        return _ws.Range(r1, c1, r2, c2);
    }

    // ================================================================ Tastatur

    protected override void OnKeyDown(KeyEventArgs e)
    {
        base.OnKeyDown(e);
        if (_ws == null || _editing || e.Handled) return;
        var shift = Keyboard.Modifiers.HasFlag(ModifierKeys.Shift);
        var ctrl = Keyboard.Modifiers.HasFlag(ModifierKeys.Control);
        var key = e.Key == Key.System ? e.SystemKey : e.Key;
        var (r, c) = Active;

        switch (key)
        {
            case Key.Up: Move(ctrl ? JumpRow(-1) : r - 1, c, shift); break;
            case Key.Down: Move(ctrl ? JumpRow(1) : r + 1, c, shift); break;
            case Key.Left: Move(r, ctrl ? JumpCol(-1) : c - 1, shift); break;
            case Key.Right: Move(r, ctrl ? JumpCol(1) : c + 1, shift); break;
            case Key.PageDown: Move(r + VisibleRows, c, shift); break;
            case Key.PageUp: Move(r - VisibleRows, c, shift); break;
            case Key.Home:
                if (ctrl) Move(1, 1, shift); else Move(r, 1, shift);
                break;
            case Key.End when ctrl:
            {
                var last = _ws.LastCellUsed();
                Move(last?.Address.RowNumber ?? 1, last?.Address.ColumnNumber ?? 1, shift);
                break;
            }
            case Key.Enter:
                MoveWithinSelection(shift ? -1 : 1, 0); break;
            case Key.Tab:
                MoveWithinSelection(0, shift ? -1 : 1); break;
            case Key.F2:
                BeginEdit(null, caretMode: true); break;
            case Key.Delete:
                ClearContents(); break;
            case Key.Back:
                Changing?.Invoke();
                _ws.Cell(r, c).Clear(XLClearOptions.Contents);
                Changed?.Invoke();
                BeginEdit("", caretMode: false);
                break;
            default:
                return;
        }
        e.Handled = true;
    }

    void Move(int r, int c, bool extend) => SetActive(r, c, extend);

    void MoveWithinSelection(int dr, int dc)
    {
        if (IsSingleCell || WholeColumns || WholeRows) { SetActive(Active.R + dr, Active.C + dc, false); return; }
        // In einer markierten Fläche bleibt Enter/Tab innerhalb der Auswahl
        var (r, c) = (Active.R + dr, Active.C + dc);
        if (dc != 0)
        {
            if (c > SelRight) { c = SelLeft; r++; } else if (c < SelLeft) { c = SelRight; r--; }
            if (r > SelBottom) r = SelTop; else if (r < SelTop) r = SelBottom;
        }
        else
        {
            if (r > SelBottom) { r = SelTop; c++; } else if (r < SelTop) { r = SelBottom; c--; }
            if (c > SelRight) c = SelLeft; else if (c < SelLeft) c = SelRight;
        }
        Active = (r, c);
        EnsureVisible(r, c);
        OnSelection();
    }

    bool Empty(int r, int c) => _ws == null || r < 1 || c < 1 || r > MaxRow || c > MaxCol || _ws.Cell(r, c).IsEmpty();

    int JumpRow(int d)
    {
        var (r, c) = Active;
        var last = _ws?.LastRowUsed()?.RowNumber() ?? 1;
        if (d > 0 && r >= last) return MaxRow;
        if (!Empty(r, c) && !Empty(r + d, c)) { while (r + d >= 1 && r + d <= last && !Empty(r + d, c)) r += d; return r; }
        r += d;
        while (r >= 1 && r <= last && Empty(r, c)) r += d;
        return Math.Clamp(r, 1, d > 0 && r > last ? MaxRow : last);
    }

    int JumpCol(int d)
    {
        var (r, c) = Active;
        var last = _ws?.LastColumnUsed()?.ColumnNumber() ?? 1;
        if (d > 0 && c >= last) return MaxCol;
        if (!Empty(r, c) && !Empty(r, c + d)) { while (c + d >= 1 && c + d <= last && !Empty(r, c + d)) c += d; return c; }
        c += d;
        while (c >= 1 && c <= last && Empty(r, c)) c += d;
        return Math.Clamp(c, 1, d > 0 && c > last ? MaxCol : last);
    }

    protected override void OnTextInput(TextCompositionEventArgs e)
    {
        base.OnTextInput(e);
        if (_ws == null || _editing || string.IsNullOrEmpty(e.Text) || char.IsControl(e.Text[0])) return;
        if (Keyboard.Modifiers.HasFlag(ModifierKeys.Control) && !Keyboard.Modifiers.HasFlag(ModifierKeys.Alt)) return;
        BeginEdit(e.Text, caretMode: false);
        e.Handled = true;
    }

    // ================================================================ Bearbeiten

    readonly TextBox _editor;
    bool _editing, _caretMode;
    public bool IsEditing => _editing;
    public string EditorText => _editor.Text;

    /// <summary>Startet die Bearbeitung der aktiven Zelle. text = null → bisherigen Inhalt bearbeiten.</summary>
    public void BeginEdit(string? text, bool caretMode)
    {
        if (_ws == null) return;
        EnsureVisible(Active.R, Active.C);
        var cell = _ws.Cell(Active.R, Active.C);
        _editing = true;
        _caretMode = caretMode;
        var f = cell.Style.Font;
        _editor.FontFamily = new FontFamily((string.IsNullOrWhiteSpace(f.FontName) ? "Calibri" : f.FontName) + ", Calibri");
        _editor.FontSize = (f.FontSize <= 0 ? 11 : f.FontSize) * 96 / 72;
        _editor.FontWeight = f.Bold ? FontWeights.Bold : FontWeights.Normal;
        _editor.FontStyle = f.Italic ? FontStyles.Italic : FontStyles.Normal;
        _editor.Text = text ?? CellText.EditText(cell);
        _editor.Visibility = Visibility.Visible;
        PositionEditor();
        _editor.Focus();
        _editor.CaretIndex = _editor.Text.Length;
        EditTextChanged?.Invoke(_editor.Text);
        InvalidateVisual();
    }

    void PositionEditor()
    {
        if (!_editing) return;
        var rect = CellRect(Active.R, Active.C, VisibleMerges(Active.R, Active.C, Active.R, Active.C));
        _editor.LayoutTransform = new ScaleTransform(_zoom, _zoom);
        SetLeft(_editor, (rect.X - 1) * _zoom);
        SetTop(_editor, (rect.Y - 1) * _zoom);
        _editor.MinWidth = rect.Width + 3;
        _editor.Height = Math.Max(rect.Height + 3, _editor.FontSize * 1.35 + 4);
        FitEditor();
    }

    void FitEditor()
    {
        _editor.MaxWidth = Math.Max(_editor.MinWidth, ViewW - (GetLeft(_editor) / _zoom) - 4);
    }

    /// <summary>Übernimmt die Eingabe und bewegt die Auswahl um (dr, dc).</summary>
    public void CommitEdit(int dr, int dc) => CommitText(_editing ? _editor.Text : null, dr, dc);

    /// <summary>Schreibt Text in die aktive Zelle (auch aus der Bearbeitungsleiste).</summary>
    public void CommitText(string? text, int dr, int dc)
    {
        var wasEditing = _editing;
        EndEditor();
        if (_ws != null && text != null)
        {
            var cell = _ws.Cell(Active.R, Active.C);
            if (text != CellText.EditText(cell))
            {
                Changing?.Invoke();
                try { CellText.Apply(cell, text); }
                catch (Exception ex)
                {
                    MessageBox.Show(Window.GetWindow(this)!, "Diese Eingabe konnte nicht übernommen werden:\n\n" + ex.Message, App.AppName,
                        MessageBoxButton.OK, MessageBoxImage.Warning);
                }
                Changed?.Invoke();
            }
        }
        if (dr != 0 || dc != 0) MoveWithinSelection(dr, dc);
        else OnSelection();
        if (wasEditing || text != null) Focus();
    }

    public void CancelEdit()
    {
        if (!_editing) return;
        EndEditor();
        OnSelection();
        Focus();
    }

    void EndEditor()
    {
        if (!_editing) return;
        _editing = false;
        _editor.Visibility = Visibility.Collapsed;
        InvalidateVisual();
    }

    void Editor_PreviewKeyDown(object sender, KeyEventArgs e)
    {
        var shift = Keyboard.Modifiers.HasFlag(ModifierKeys.Shift);
        switch (e.Key)
        {
            case Key.Enter when Keyboard.Modifiers.HasFlag(ModifierKeys.Alt):
                // Zeilenumbruch in der Zelle
                var i = _editor.CaretIndex;
                _editor.Text = _editor.Text.Insert(i, "\n");
                _editor.CaretIndex = i + 1;
                break;
            case Key.Enter: CommitEdit(shift ? -1 : 1, 0); break;
            case Key.Tab: CommitEdit(0, shift ? -1 : 1); break;
            case Key.Escape: CancelEdit(); break;
            case Key.Up when !_caretMode: CommitEdit(-1, 0); break;
            case Key.Down when !_caretMode: CommitEdit(1, 0); break;
            case Key.Left when !_caretMode && !IsFormulaInput(_editor): CommitEdit(0, -1); break;
            case Key.Right when !_caretMode && !IsFormulaInput(_editor): CommitEdit(0, 1); break;
            case Key.F2: _caretMode = !_caretMode; break;
            default: return;
        }
        e.Handled = true;
    }

    static bool IsFormulaInput(TextBox t) => t.Text.StartsWith('=');

    /// <summary>Wohin ein Klick einen Zellbezug einfügen soll (oder null = normale Auswahl).</summary>
    TextBox? FormulaTarget()
    {
        TextBox? box = _editing ? _editor : (FormulaBar != null && FormulaBar.IsKeyboardFocused ? FormulaBar : null);
        if (box == null || !box.Text.StartsWith('=')) return null;
        var i = box.SelectionStart;
        if (i == 0) return null;
        var prev = box.Text[i - 1];
        return "=(;+-*/&<>:^ ".Contains(prev) || box.SelectionLength > 0 ? box : null;
    }

    void InsertReference(int r1, int c1, int r2, int c2, bool start)
    {
        var box = _refBox;
        if (box == null) return;
        var a = CellText.ColName(c1) + r1;
        if (r1 != r2 || c1 != c2) a += ":" + CellText.ColName(c2) + r2;
        if (start)
        {
            _refStart = box.SelectionStart;
            _refLen = box.SelectionLength;
        }
        box.Text = box.Text.Remove(_refStart, Math.Min(_refLen, box.Text.Length - _refStart)).Insert(_refStart, a);
        _refLen = a.Length;
        box.SelectionStart = _refStart;
        box.SelectionLength = _refLen;
        box.Focus();
        if (box == FormulaBar && _editing) _editor.Text = box.Text;
    }

    // ================================================================ Bearbeitungsfunktionen

    public void ClearContents()
    {
        var range = SelectedRange();
        if (range == null) return;
        Changing?.Invoke();
        range.Clear(XLClearOptions.Contents);
        Changed?.Invoke();
    }

    /// <summary>Wie Excels Ausfüllkästchen: kopiert Formeln (mit angepassten Bezügen) und setzt Reihen fort.</summary>
    public void FillRange(int sr1, int sc1, int sr2, int sc2, int tr1, int tc1, int tr2, int tc2)
    {
        if (_ws == null) return;
        Changing?.Invoke();
        bool vertical = tc1 == sc1 && tc2 == sc2;
        if (vertical)
        {
            var down = tr2 > sr2;
            for (var c = sc1; c <= sc2; c++)
            {
                var src = Enumerable.Range(sr1, sr2 - sr1 + 1).Select(r => _ws.Cell(r, c)).ToList();
                var targets = down ? Enumerable.Range(sr2 + 1, tr2 - sr2).ToList() : Enumerable.Range(tr1, sr1 - tr1).Reverse().ToList();
                FillLine(src, down, targets.Select(r => _ws.Cell(r, c)).ToList());
            }
        }
        else
        {
            var rightward = tc2 > sc2;
            for (var r = sr1; r <= sr2; r++)
            {
                var src = Enumerable.Range(sc1, sc2 - sc1 + 1).Select(c => _ws.Cell(r, c)).ToList();
                var targets = rightward ? Enumerable.Range(sc2 + 1, tc2 - sc2).ToList() : Enumerable.Range(tc1, sc1 - tc1).Reverse().ToList();
                FillLine(src, rightward, targets.Select(c => _ws.Cell(r, c)).ToList());
            }
        }
        Changed?.Invoke();
    }

    static readonly string[] Monate = { "Januar", "Februar", "März", "April", "Mai", "Juni", "Juli", "August", "September", "Oktober", "November", "Dezember" };
    static readonly string[] MonateKurz = { "Jan", "Feb", "Mär", "Apr", "Mai", "Jun", "Jul", "Aug", "Sep", "Okt", "Nov", "Dez" };
    static readonly string[] Tage = { "Montag", "Dienstag", "Mittwoch", "Donnerstag", "Freitag", "Samstag", "Sonntag" };
    static readonly string[] TageKurz = { "Mo", "Di", "Mi", "Do", "Fr", "Sa", "So" };

    static void FillLine(List<IXLCell> src, bool forward, List<IXLCell> targets)
    {
        var ordered = forward ? src : Enumerable.Reverse(src).ToList();
        var k = ordered.Count;

        // Zahlenreihe mit festem Abstand (z. B. 1, 2 → 3, 4, 5)
        double? step = null;
        if (k >= 2 && ordered.All(x => !x.HasFormula && x.Value.Type == XLDataType.Number))
        {
            var d = ordered[1].Value.GetNumber() - ordered[0].Value.GetNumber();
            var ok = true;
            for (var i = 2; i < k; i++) if (Math.Abs(ordered[i].Value.GetNumber() - ordered[i - 1].Value.GetNumber() - d) > 1e-9) ok = false;
            if (ok) step = d;
        }

        for (var i = 0; i < targets.Count; i++)
        {
            var t = targets[i];
            var s = ordered[i % k];
            t.Style = s.Style;
            if (s.HasFormula) { t.FormulaR1C1 = s.FormulaR1C1; continue; }
            var v = s.Value;
            var n = i / k + 1; // wievielte Wiederholung
            if (step is { } st)
                t.Value = ordered[k - 1].Value.GetNumber() + st * (i + 1);
            else if (k == 1 && v.Type == XLDataType.DateTime)
                t.Value = v.GetDateTime().AddDays(forward ? n : -n);
            else if (v.Type == XLDataType.Text && NextInSeries(v.GetText(), forward ? n : -n) is { } next)
                t.Value = next;
            else
                t.Value = v;
        }
    }

    /// <summary>Januar → Februar, Mo → Di, „Woche 1“ → „Woche 2“</summary>
    static string? NextInSeries(string s, int n)
    {
        foreach (var list in new[] { Monate, MonateKurz, Tage, TageKurz })
        {
            var i = Array.FindIndex(list, x => x.Equals(s, StringComparison.OrdinalIgnoreCase));
            if (i >= 0) return list[((i + n) % list.Length + list.Length) % list.Length];
        }
        var m = Regex.Match(s, @"^(.*?)(\d+)$");
        if (m.Success && m.Groups[1].Value.Length > 0)
        {
            var num = long.Parse(m.Groups[2].Value) + n;
            return num < 0 ? null : m.Groups[1].Value + num.ToString().PadLeft(m.Groups[2].Value.Length, '0');
        }
        return null;
    }

    /// <summary>Strg+D: obere Zeile der Auswahl nach unten ausfüllen.</summary>
    public void FillDown()
    {
        if (SelBottom <= SelTop) return;
        FillRange(SelTop, SelLeft, SelTop, SelRight, SelTop, SelLeft, SelBottom, SelRight);
    }

    public void AutoFitColumn(int c)
    {
        if (_ws == null) return;
        double max = 0;
        try
        {
            foreach (var cell in _ws.Column(c).CellsUsed())
            {
                var s = CellText.Display(cell, out _);
                if (s.Length == 0) continue;
                var f = cell.Style.Font;
                var ft = Text(s, Face(f.FontName, f.Bold, f.Italic), f.FontSize <= 0 ? 11 : f.FontSize, Brushes.Black);
                max = Math.Max(max, ft.WidthIncludingTrailingWhitespace);
            }
        }
        catch { }
        if (max <= 0) max = 57;
        Changing?.Invoke();
        _ws.Column(c).Width = PxToWidth(Math.Min(max + 10, 900));
        _colW.Remove(c);
        Changed?.Invoke();
    }

    // ================================================================ Zwischenablage

    sealed class ClipData { public string Text = ""; public IXLWorksheet Sheet = null!; public int R1, C1, R2, C2; public bool Cut; }
    static ClipData? _clip;

    public void Copy(bool cut)
    {
        var range = SelectedRange();
        if (range == null || _ws == null) return;
        var a = range.RangeAddress;
        var sb = new StringBuilder();
        for (var r = a.FirstAddress.RowNumber; r <= a.LastAddress.RowNumber; r++)
        {
            for (var c = a.FirstAddress.ColumnNumber; c <= a.LastAddress.ColumnNumber; c++)
            {
                if (c > a.FirstAddress.ColumnNumber) sb.Append('\t');
                var s = CellText.Display(_ws.Cell(r, c), out _);
                if (s.Contains('\t') || s.Contains('\n') || s.Contains('"')) s = "\"" + s.Replace("\"", "\"\"") + "\"";
                sb.Append(s);
            }
            sb.Append("\r\n");
        }
        var text = sb.ToString();
        try { Clipboard.SetText(text); } catch { }
        _clip = new ClipData
        {
            Text = text, Sheet = _ws, Cut = cut,
            R1 = a.FirstAddress.RowNumber, C1 = a.FirstAddress.ColumnNumber, R2 = a.LastAddress.RowNumber, C2 = a.LastAddress.ColumnNumber
        };
    }

    public void Paste()
    {
        if (_ws == null) return;
        string text;
        try { text = Clipboard.ContainsText() ? Clipboard.GetText() : ""; } catch { text = ""; }
        if (text.Length == 0) return;
        Changing?.Invoke();
        try
        {
            if (_clip != null && _clip.Text == text)
            {
                // Aus WomTabelle selbst: mit Formeln und Formaten
                var src = _clip.Sheet.Range(_clip.R1, _clip.C1, _clip.R2, _clip.C2);
                int h = _clip.R2 - _clip.R1 + 1, w = _clip.C2 - _clip.C1 + 1;
                // Mehrere Zielzellen markiert und Quelle ist eine Zelle → in alle einfügen
                var reps = h == 1 && w == 1 && !IsSingleCell && !WholeColumns && !WholeRows
                    ? (from r in Enumerable.Range(SelTop, SelBottom - SelTop + 1) from c in Enumerable.Range(SelLeft, SelRight - SelLeft + 1) select (r, c)).ToArray()
                    : new[] { (SelTop, SelLeft) };
                if (_clip.Cut)
                {
                    // Erst zwischenspeichern, dann Quelle leeren, dann einfügen (falls sich die Bereiche überschneiden)
                    using var tmpWb = new XLWorkbook();
                    var tmp = tmpWb.AddWorksheet("x");
                    src.CopyTo(tmp.Cell(1, 1));
                    src.Clear();
                    tmp.Range(1, 1, h, w).CopyTo(_ws.Cell(SelTop, SelLeft));
                    _clip = null;
                    try { Clipboard.Clear(); } catch { }
                }
                else foreach (var (r, c) in reps) src.CopyTo(_ws.Cell(r, c));
                Select(SelTop, SelLeft, SelTop + (reps.Length > 1 ? SelBottom - SelTop : h - 1), SelLeft + (reps.Length > 1 ? SelRight - SelLeft : w - 1));
            }
            else
            {
                // Von außen (z. B. aus Excel oder einer Webseite): Text mit Tabulatoren
                var rows = ParseTsv(text);
                for (var i = 0; i < rows.Count; i++)
                    for (var j = 0; j < rows[i].Count; j++)
                        CellText.Apply(_ws.Cell(SelTop + i, SelLeft + j), rows[i][j]);
                if (rows.Count > 0) Select(SelTop, SelLeft, SelTop + rows.Count - 1, SelLeft + Math.Max(0, rows.Max(x => x.Count) - 1));
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show(Window.GetWindow(this)!, "Einfügen nicht möglich:\n\n" + ex.Message, App.AppName, MessageBoxButton.OK, MessageBoxImage.Warning);
        }
        Changed?.Invoke();
    }

    static List<List<string>> ParseTsv(string text)
    {
        var rows = new List<List<string>>();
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
            if (ch == '"' && sb.Length == 0) { q = true; continue; }
            if (ch == '\t') { row.Add(sb.ToString()); sb.Clear(); continue; }
            if (ch == '\r') continue;
            if (ch == '\n') { row.Add(sb.ToString()); sb.Clear(); rows.Add(row); row = new List<string>(); continue; }
            sb.Append(ch);
        }
        if (sb.Length > 0 || row.Count > 0) { row.Add(sb.ToString()); rows.Add(row); }
        return rows;
    }
}
