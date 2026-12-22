using System.ComponentModel;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using ClosedXML.Excel;
using Microsoft.Win32;

namespace WomOffice.Tabelle;

public partial class TabelleWindow : Window
{
    static readonly CultureInfo De = new("de-DE");
    static readonly string[] Fonts = { "Calibri", "Aptos", "Arial", "Cambria", "Segoe UI", "Tahoma", "Times New Roman", "Verdana", "Georgia", "Courier New" };
    static readonly double[] Sizes = { 8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36 };

    XLWorkbook _wb = null!;
    string? _path;
    bool _dirty, _updatingUi;
    readonly List<byte[]> _undo = new(), _redo = new();
    Color _fontColor = Color.FromRgb(0xC0, 0, 0), _fillColor = Color.FromRgb(0xFF, 0xFF, 0);

    public TabelleWindow(string? file)
    {
        InitializeComponent();
        Icon = Ui.AppIcon(true);
        Ui.FitToScreen(this, maximize: true);
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

        foreach (var f in Fonts) FontBox.Items.Add(f);
        foreach (var s in Sizes) SizeBox.Items.Add(s.ToString(De));

        Cells.Changing += PushUndo;
        Cells.Changed += AfterChange;
        Cells.SelectionChanged += UpdateSelectionUi;
        Cells.ScrollChanged += UpdateScrollBars;
        Cells.EditTextChanged += t => { if (!FxBox.IsKeyboardFocused) { _updatingUi = true; FxBox.Text = t; _updatingUi = false; } };
        Cells.FormulaBar = FxBox;
        Cells.Zoom = Settings.Current.ZoomTabelle;
        ZoomText.Text = $"{Cells.Zoom * 100:0} %";

        PreviewKeyDown += Window_PreviewKeyDown;
        Closing += Window_Closing;
        Loaded += (_, _) => Cells.Focus();

        NewWorkbook();
        if (file != null) Dispatcher.BeginInvoke(() => OpenFile(file));
    }

    IXLWorksheet Ws => Cells.Sheet!;

    // ================================================================ Datei

    void NewWorkbook()
    {
        _wb = new XLWorkbook();
        _wb.Style.Font.FontName = "Calibri";
        _wb.Style.Font.FontSize = 11;
        _wb.AddWorksheet("Tabelle1");
        _path = null;
        _dirty = false;
        _undo.Clear(); _redo.Clear();
        HideInfo();
        ShowSheet(0);
        UpdateTitle();
    }

    void ShowSheet(int index, (int, int, int, int)? sel = null)
    {
        index = Math.Clamp(index, 0, _wb.Worksheets.Count - 1);
        Cells.Sheet = _wb.Worksheet(index + 1);
        try { _wb.Worksheet(index + 1).SetTabActive(); } catch { }
        if (sel is { } s) Cells.Select(s.Item1, s.Item2, s.Item3, s.Item4);
        BuildTabs();
        UpdateScrollBars();
        UpdateSelectionUi();
    }

    int CurrentSheetIndex => Cells.Sheet == null ? 0 : Cells.Sheet.Position - 1;

    void UpdateTitle()
    {
        var name = _path == null ? "Neue Tabelle" : Path.GetFileName(_path);
        DocTitle.Text = name + (_dirty ? "  •  geändert" : "");
        Title = name + " – WomCalc " + Aktualisierung.AktuellText;
    }

    bool ConfirmDiscard()
    {
        if (!_dirty) return true;
        var r = Ui.AskSave(this, _path == null ? "Neue Tabelle" : Path.GetFileName(_path));
        if (r == MessageBoxResult.Cancel) return false;
        if (r == MessageBoxResult.Yes) return Save(false);
        return true;
    }

    void New_Click(object sender, RoutedEventArgs e)
    {
        if (!ConfirmDiscard()) return;
        NewWorkbook();
    }

    void Open_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFileDialog
        {
            Filter = "Tabellen (*.xlsx;*.xlsm;*.csv)|*.xlsx;*.xlsm;*.csv|Excel-Dateien (*.xlsx)|*.xlsx;*.xlsm|CSV-Dateien (*.csv)|*.csv|Alle Dateien|*.*",
            Title = "Tabelle öffnen"
        };
        if (dlg.ShowDialog(this) != true) return;
        OpenFile(dlg.FileName);
    }

    void Recent_Click(object sender, RoutedEventArgs e) => Ui.ShowRecent(RecentBtn, OpenFile);

    void OpenFile(string file)
    {
        if (!File.Exists(file)) { Ui.Error(this, "Die Datei wurde nicht gefunden:\n" + file); return; }
        if (!ConfirmDiscard()) return;
        var ext = Path.GetExtension(file).ToLowerInvariant();
        if (ext is ".xls" or ".ods")
        {
            Ui.Error(this, $"Das Format „{ext}“ kann WomCalc leider nicht öffnen.\n\n" +
                "Tipp: Öffnen Sie die Datei einmal in Excel oder LibreOffice und speichern Sie sie als „Excel-Arbeitsmappe (.xlsx)“.");
            return;
        }
        try
        {
            Mouse.OverrideCursor = Cursors.Wait;
            XLWorkbook wb;
            if (ext == ".csv") wb = CsvIo.Load(file);
            else wb = new XLWorkbook(new MemoryStream(File.ReadAllBytes(file)));
            _wb = wb;
            _path = file;
            _dirty = false;
            _undo.Clear(); _redo.Clear();
            var active = 0;
            try { active = Math.Max(0, (_wb.Worksheets.FirstOrDefault(w => w.TabActive)?.Position ?? 1) - 1); } catch { }
            ShowSheet(active);
            UpdateTitle();
            Settings.Current.AddRecent(file);
            CheckUnsupported(file, ext);
        }
        catch (Exception ex)
        {
            Ui.Error(this, "Die Datei konnte nicht geöffnet werden:\n\n" + ex.Message +
                (ex is IOException ? "\n\nIst sie vielleicht noch in einem anderen Programm geöffnet?" : ""));
        }
        finally { Mouse.OverrideCursor = null; }
    }

    void CheckUnsupported(string file, string ext)
    {
        HideInfo();
        if (ext == ".csv") { ShowInfo("CSV-Datei geöffnet. Beim Speichern als CSV bleiben nur die Werte des ersten Blatts erhalten – Formeln und Formatierung speichern Sie mit „Speichern unter“ als .xlsx."); return; }
        try
        {
            using var doc = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(file, false);
            var parts = doc.WorkbookPart?.WorksheetParts ?? Enumerable.Empty<DocumentFormat.OpenXml.Packaging.WorksheetPart>();
            var charts = parts.Any(p => p.DrawingsPart?.ChartParts.Any() == true);
            var pivots = parts.Any(p => p.PivotTableParts.Any());
            if (charts || pivots)
                ShowInfo("Hinweis: Diese Datei enthält " + (charts && pivots ? "Diagramme und Pivot-Tabellen" : charts ? "Diagramme" : "Pivot-Tabellen") +
                    ". WomCalc zeigt sie nicht an und kann sie beim Speichern nicht erhalten. Speichern Sie Änderungen am besten mit „Speichern unter“ unter einem neuen Namen.");
        }
        catch { }
    }

    void Save_Click(object sender, RoutedEventArgs e) => Save(false);
    void SaveAs_Click(object sender, RoutedEventArgs e) => Save(true);

    bool Save(bool askName)
    {
        Cells.CommitEdit(0, 0);
        var path = _path;
        var ext = path == null ? "" : Path.GetExtension(path).ToLowerInvariant();
        if (askName || path == null || ext is not (".xlsx" or ".xlsm" or ".csv"))
        {
            var dlg = new SaveFileDialog
            {
                Filter = "Excel-Arbeitsmappe (*.xlsx)|*.xlsx|CSV (Werte mit Semikolon getrennt) (*.csv)|*.csv",
                FileName = path == null ? "Tabelle" : Path.GetFileNameWithoutExtension(path),
                Title = "Tabelle speichern", AddExtension = true, DefaultExt = ".xlsx"
            };
            if (path != null && Directory.Exists(Path.GetDirectoryName(path))) dlg.InitialDirectory = Path.GetDirectoryName(path);
            if (dlg.ShowDialog(this) != true) return false;
            path = dlg.FileName;
            ext = Path.GetExtension(path).ToLowerInvariant();
        }
        try
        {
            Mouse.OverrideCursor = Cursors.Wait;
            if (ext == ".csv")
            {
                var tmp = path + ".wom-tmp";
                CsvIo.Save(Ws, tmp);
                File.Move(tmp, path!, true);
            }
            else XlDatei.Speichern(_wb, path!);
            _path = path;
            _dirty = false;
            UpdateTitle();
            Settings.Current.AddRecent(path!);
            return true;
        }
        catch (Exception ex)
        {
            try { File.Delete(path + ".wom-tmp"); } catch { }
            Ui.Error(this, "Speichern war nicht möglich:\n\n" + ex.Message +
                (ex is IOException or UnauthorizedAccessException ? "\n\nIst die Datei vielleicht noch in einem anderen Programm (z. B. Excel) geöffnet?" : ""));
            return false;
        }
        finally { Mouse.OverrideCursor = null; }
    }

    void Window_Closing(object? sender, CancelEventArgs e)
    {
        Cells.CommitEdit(0, 0);
        if (!ConfirmDiscard()) { e.Cancel = true; return; }
        Settings.Current.ZoomTabelle = Cells.Zoom;
        Settings.Current.Save();
    }

    // ================================================================ Rückgängig

    byte[] Snapshot()
    {
        var ms = new MemoryStream();   // nicht schließen: ClosedXML liest später daraus
        _wb.SaveAs(ms);
        return ms.ToArray();
    }

    void PushUndo()
    {
        try
        {
            _undo.Add(Snapshot());
            if (_undo.Count > 40) _undo.RemoveAt(0);
            _redo.Clear();
        }
        catch { }
    }

    void Restore(byte[] data)
    {
        var idx = CurrentSheetIndex;
        var sel = (Cells.SelTop, Cells.SelLeft, Cells.SelBottom, Cells.SelRight);
        var top = Cells.TopRow; var left = Cells.LeftCol;
        _wb = new XLWorkbook(new MemoryStream(data));
        ShowSheet(idx, sel);
        Cells.ScrollTo(top, left);
        _dirty = true;
        UpdateTitle();
    }

    void Undo_Click(object sender, RoutedEventArgs e) => Undo();
    void Redo_Click(object sender, RoutedEventArgs e) => Redo();

    void Undo()
    {
        Cells.CancelEdit();
        if (_undo.Count == 0) return;
        _redo.Add(Snapshot());
        var data = _undo[^1];
        _undo.RemoveAt(_undo.Count - 1);
        Restore(data);
    }

    void Redo()
    {
        if (_redo.Count == 0) return;
        _undo.Add(Snapshot());
        var data = _redo[^1];
        _redo.RemoveAt(_redo.Count - 1);
        Restore(data);
    }

    void AfterChange()
    {
        _dirty = true;
        Cells.ResetSizes();
        Cells.InvalidateVisual();
        UpdateTitle();
        UpdateSelectionUi();
        UpdateScrollBars();
    }

    // ================================================================ Anzeige Auswahl / Rollen

    void UpdateSelectionUi()
    {
        if (Cells.Sheet == null) return;
        _updatingUi = true;
        try
        {
            NameBox.Text = Cells.SelectionAddress;
            var cell = Ws.Cell(Cells.Active.R, Cells.Active.C);
            if (!Cells.IsEditing) FxBox.Text = CellText.EditText(cell);
            var st = cell.Style;
            BoldBtn.IsChecked = st.Font.Bold;
            ItalicBtn.IsChecked = st.Font.Italic;
            UnderBtn.IsChecked = st.Font.Underline != XLFontUnderlineValues.None;
            WrapBtn.IsChecked = st.Alignment.WrapText;
            FontBox.Text = st.Font.FontName;
            SizeBox.Text = st.Font.FontSize.ToString(De);
            var fmt = st.NumberFormat.Format ?? "";
            FormatBox.SelectedItem = FormatBox.Items.OfType<ComboBoxItem>().FirstOrDefault(i => (string)i.Tag == fmt)
                                     ?? (fmt.Length == 0 ? FormatBox.Items[0] : null);
        }
        catch { }
        finally { _updatingUi = false; }
        UpdateStatus();
    }

    void UpdateStatus()
    {
        if (Cells.IsSingleCell) { StatusText.Text = ""; return; }
        try
        {
            var range = Cells.SelectedRange();
            if (range == null) return;
            double sum = 0; int nums = 0, count = 0;
            foreach (var c in range.CellsUsed())
            {
                count++;
                var v = c.Value;
                if (v.Type == XLDataType.Number) { sum += v.GetNumber(); nums++; }
            }
            StatusText.Text = nums > 0
                ? $"Summe: {sum.ToString("#,##0.##", De)}     Mittelwert: {(sum / nums).ToString("#,##0.##", De)}     Anzahl: {count}"
                : count > 0 ? $"Anzahl: {count}" : "";
        }
        catch { StatusText.Text = ""; }
    }

    void UpdateScrollBars()
    {
        if (Cells.Sheet == null) return;
        var lastRow = Ws.LastRowUsed()?.RowNumber() ?? 1;
        var lastCol = Ws.LastColumnUsed()?.ColumnNumber() ?? 1;
        VScroll.Maximum = Math.Max(Math.Max(lastRow + 30, Cells.TopRow + Cells.VisibleRows), 100);
        VScroll.ViewportSize = Cells.VisibleRows;
        VScroll.LargeChange = Cells.VisibleRows;
        VScroll.Value = Cells.TopRow;
        HScroll.Maximum = Math.Max(Math.Max(lastCol + 10, Cells.LeftCol + Cells.VisibleCols), 26);
        HScroll.ViewportSize = Cells.VisibleCols;
        HScroll.LargeChange = Cells.VisibleCols;
        HScroll.Value = Cells.LeftCol;
        ZoomText.Text = $"{Cells.Zoom * 100:0} %";
    }

    void VScroll_Scroll(object sender, ScrollEventArgs e) => Cells.ScrollTo((int)Math.Round(VScroll.Value), Cells.LeftCol);
    void HScroll_Scroll(object sender, ScrollEventArgs e) => Cells.ScrollTo(Cells.TopRow, (int)Math.Round(HScroll.Value));

    void ZoomIn_Click(object sender, RoutedEventArgs e) => Cells.Zoom = Math.Round((Cells.Zoom + 0.1) * 10) / 10;
    void ZoomOut_Click(object sender, RoutedEventArgs e) => Cells.Zoom = Math.Round((Cells.Zoom - 0.1) * 10) / 10;

    // ================================================================ Bearbeitungsleiste

    void NameBox_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key != Key.Enter) return;
        var m = Regex.Match(NameBox.Text.Trim().ToUpperInvariant(), @"^\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$");
        if (m.Success)
        {
            int c1 = ColNumber(m.Groups[1].Value), r1 = int.Parse(m.Groups[2].Value);
            int c2 = m.Groups[3].Success ? ColNumber(m.Groups[3].Value) : c1, r2 = m.Groups[4].Success ? int.Parse(m.Groups[4].Value) : r1;
            Cells.Select(r1, c1, r2, c2);
            Cells.EnsureVisible(Math.Min(r1, r2), Math.Min(c1, c2));
        }
        Cells.Focus();
        e.Handled = true;
    }

    static int ColNumber(string s) => s.Aggregate(0, (n, ch) => n * 26 + (ch - 'A' + 1));

    void FxBox_PreviewKeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter)
        {
            Cells.CommitText(FxBox.Text, Keyboard.Modifiers.HasFlag(ModifierKeys.Shift) ? -1 : 1, 0);
            e.Handled = true;
        }
        else if (e.Key == Key.Escape)
        {
            Cells.CancelEdit();
            UpdateSelectionUi();
            Cells.Focus();
            e.Handled = true;
        }
    }

    void FxBox_TextChanged(object sender, TextChangedEventArgs e)
    {
        if (_updatingUi || !FxBox.IsKeyboardFocused) return;
        // Beim Tippen oben die Zelle unten mitführen
        if (!Cells.IsEditing)
        {
            var caret = FxBox.CaretIndex;
            Cells.BeginEdit(FxBox.Text, caretMode: true);
            FxBox.Focus();
            FxBox.CaretIndex = caret;
        }
    }

    // ================================================================ Tastatur

    void Window_PreviewKeyDown(object sender, KeyEventArgs e)
    {
        var ctrl = Keyboard.Modifiers.HasFlag(ModifierKeys.Control);
        var inText = Keyboard.FocusedElement is TextBox tb && (tb == FxBox || tb == NameBox || tb == FindBox || tb.TemplatedParent is ComboBox || Cells.IsEditing);
        if (e.Key == Key.F5 || (!ctrl && e.Key != Key.Escape)) return;

        if (e.Key == Key.Escape && FindPanel.Visibility == Visibility.Visible && !Cells.IsEditing) { FindClose_Click(this, e); e.Handled = true; return; }
        if (!ctrl) return;

        switch (e.Key)
        {
            case Key.S: Save(false); break;
            case Key.O: Open_Click(this, e); break;
            case Key.N: New_Click(this, e); break;
            case Key.P: Print_Click(this, e); break;
            case Key.F: Find_Click(this, e); break;
            case Key.Z when !inText: Undo(); break;
            case Key.Y when !inText: Redo(); break;
            case Key.C when !inText: Cells.Copy(false); break;
            case Key.X when !inText: Cells.Copy(true); break;
            case Key.V when !inText: Cells.Paste(); break;
            case Key.B when !inText: Bold_Click(this, e); break;
            case Key.I when !inText: Italic_Click(this, e); break;
            case Key.U when !inText: Underline_Click(this, e); break;
            case Key.D when !inText: Cells.FillDown(); break;
            case Key.A when !inText: Cells.Select(1, 1, SheetGrid.MaxRow, SheetGrid.MaxCol); break;
            default: return;
        }
        e.Handled = true;
    }

    // ================================================================ Zwischenablage

    void Cut_Click(object sender, RoutedEventArgs e) { Cells.CommitEdit(0, 0); Cells.Copy(true); }
    void Copy_Click(object sender, RoutedEventArgs e) { Cells.CommitEdit(0, 0); Cells.Copy(false); }
    void Paste_Click(object sender, RoutedEventArgs e) { Cells.CommitEdit(0, 0); Cells.Paste(); }

    // ================================================================ Formatieren

    /// <summary>Änderung auf alle markierten Zellen anwenden (mit Rückgängig).</summary>
    void Format(Action<IXLStyle> apply)
    {
        if (_updatingUi || Cells.Sheet == null) return;
        Cells.CommitEdit(0, 0);
        var range = Cells.SelectedRange();
        if (range == null) return;
        PushUndo();
        try { apply(range.Style); }
        catch (Exception ex) { Ui.Error(this, ex.Message); }
        AfterChange();
        Cells.Focus();
    }

    IXLStyle ActiveStyle => Ws.Cell(Cells.Active.R, Cells.Active.C).Style;

    void Bold_Click(object sender, RoutedEventArgs e) { var v = !ActiveStyle.Font.Bold; Format(s => s.Font.Bold = v); }
    void Italic_Click(object sender, RoutedEventArgs e) { var v = !ActiveStyle.Font.Italic; Format(s => s.Font.Italic = v); }
    void Underline_Click(object sender, RoutedEventArgs e)
    {
        var v = ActiveStyle.Font.Underline == XLFontUnderlineValues.None ? XLFontUnderlineValues.Single : XLFontUnderlineValues.None;
        Format(s => s.Font.Underline = v);
    }
    void Wrap_Click(object sender, RoutedEventArgs e) { var v = !ActiveStyle.Alignment.WrapText; Format(s => s.Alignment.WrapText = v); }
    void AlignLeft_Click(object sender, RoutedEventArgs e) => Format(s => s.Alignment.Horizontal = XLAlignmentHorizontalValues.Left);
    void AlignCenter_Click(object sender, RoutedEventArgs e) => Format(s => s.Alignment.Horizontal = XLAlignmentHorizontalValues.Center);
    void AlignRight_Click(object sender, RoutedEventArgs e) => Format(s => s.Alignment.Horizontal = XLAlignmentHorizontalValues.Right);

    void FontBox_Changed(object sender, SelectionChangedEventArgs e)
    {
        if (FontBox.SelectedItem is string f) Format(s => s.Font.FontName = f);
    }

    void FontBox_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter && FontBox.Text.Trim().Length > 0) { var f = FontBox.Text.Trim(); Format(s => s.Font.FontName = f); }
    }

    void SizeBox_Changed(object sender, SelectionChangedEventArgs e)
    {
        if (SizeBox.SelectedItem is string t && double.TryParse(t, NumberStyles.Float, De, out var v)) Format(s => s.Font.FontSize = v);
    }

    void SizeBox_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter && double.TryParse(SizeBox.Text, NumberStyles.Float, De, out var v) && v is >= 4 and <= 200)
            Format(s => s.Font.FontSize = v);
    }

    void FontColor_Click(object sender, RoutedEventArgs e) =>
        Ui.PickColor(FontColorBtn, "Automatisch (Schwarz)", c =>
        {
            if (c is { } col) { _fontColor = col; FontColorBar.Fill = new SolidColorBrush(col); Format(s => s.Font.FontColor = XlColors.FromWpf(col)); }
            else Format(s => s.Font.FontColor = XLColor.Black);
        });

    void FillColor_Click(object sender, RoutedEventArgs e) =>
        Ui.PickColor(FillColorBtn, "Keine Füllung", c =>
        {
            if (c is { } col) { _fillColor = col; FillColorBar.Fill = new SolidColorBrush(col); Format(s => s.Fill.BackgroundColor = XlColors.FromWpf(col)); }
            else Format(s => s.Fill.PatternType = XLFillPatternValues.None);
        });

    void FormatBox_Changed(object sender, SelectionChangedEventArgs e)
    {
        if (_updatingUi || FormatBox.SelectedItem is not ComboBoxItem item) return;
        var f = (string)item.Tag;
        Format(s =>
        {
            if (f.Length == 0) s.NumberFormat.NumberFormatId = 0;
            else s.NumberFormat.Format = f;
        });
    }

    void DecMore_Click(object sender, RoutedEventArgs e) => ChangeDecimals(+1);
    void DecLess_Click(object sender, RoutedEventArgs e) => ChangeDecimals(-1);

    void ChangeDecimals(int d)
    {
        var f = ActiveStyle.NumberFormat.Format ?? "";
        if (f.Length == 0 || f == "General")
        {
            // Aktuelle Anzahl Nachkommastellen aus dem angezeigten Wert ableiten
            var shown = CellText.Display(Ws.Cell(Cells.Active.R, Cells.Active.C), out _);
            var k = shown.Contains(',') ? shown.Length - shown.IndexOf(',') - 1 : 0;
            f = k == 0 ? "0" : "0." + new string('0', k);
        }
        var m = Regex.Match(f, @"0(\.0*)?(?=[^0.]*$)");
        if (!m.Success) return;
        var decimals = m.Groups[1].Success ? m.Groups[1].Value.Length - 1 : 0;
        decimals = Math.Clamp(decimals + d, 0, 10);
        var repl = decimals == 0 ? "0" : "0." + new string('0', decimals);
        var nf = f[..m.Index] + repl + f[(m.Index + m.Length)..];
        Format(s => s.NumberFormat.Format = nf);
    }

    void Merge_Click(object sender, RoutedEventArgs e)
    {
        var range = Cells.SelectedRange();
        if (range == null) return;
        var merged = Ws.MergedRanges.FirstOrDefault(m => m.Contains(Ws.Cell(Cells.Active.R, Cells.Active.C)));
        if (merged != null) { Format(_ => merged.Unmerge()); return; }
        if (Cells.IsSingleCell) return;
        if (range.CellsUsed().Count() > 1 &&
            !Ui.Confirm(this, "Beim Verbinden bleibt nur der Inhalt der Zelle oben links erhalten. Trotzdem verbinden?")) return;
        Format(s => { range.Merge(); range.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center; });
    }

    void Borders_Click(object sender, RoutedEventArgs e)
    {
        var menu = new ContextMenu { PlacementTarget = (UIElement)sender, Placement = PlacementMode.Bottom };
        void Add(string text, Action<IXLStyle> a)
        {
            var mi = new MenuItem { Header = text };
            mi.Click += (_, _) => Format(a);
            menu.Items.Add(mi);
        }
        Add("Alle Rahmenlinien", s => { s.Border.OutsideBorder = XLBorderStyleValues.Thin; s.Border.InsideBorder = XLBorderStyleValues.Thin; });
        Add("Außenrahmen", s => s.Border.OutsideBorder = XLBorderStyleValues.Thin);
        Add("Dicker Außenrahmen", s => s.Border.OutsideBorder = XLBorderStyleValues.Medium);
        Add("Linie unten", s => s.Border.BottomBorder = XLBorderStyleValues.Thin);
        Add("Doppelte Linie unten (Summe)", s => s.Border.BottomBorder = XLBorderStyleValues.Double);
        menu.Items.Add(new Separator());
        Add("Kein Rahmen", s => { s.Border.OutsideBorder = XLBorderStyleValues.None; s.Border.InsideBorder = XLBorderStyleValues.None; });
        menu.IsOpen = true;
    }

    // ================================================================ Formeln

    void AutoSum_Click(object sender, RoutedEventArgs e)
    {
        Cells.CommitEdit(0, 0);
        var (r, c) = Cells.Active;
        bool IsNum(int rr, int cc) { var v = Ws.Cell(rr, cc).Value; return v.Type == XLDataType.Number; }

        // Mehrere Zahlen in einer Spalte markiert → Summe direkt darunter
        if (!Cells.IsSingleCell && !Cells.WholeColumns && !Cells.WholeRows && Cells.SelLeft == Cells.SelRight)
        {
            int top = Cells.SelTop, bottom = Cells.SelBottom, col = Cells.SelLeft;
            var name = CellText.ColName(col);
            Cells.Select(bottom + 1, col, bottom + 1, col);
            Cells.CommitText($"=SUMME({name}{top}:{name}{bottom})", 0, 0);
            return;
        }
        var formula = "=SUMME()";
        if (r > 1 && IsNum(r - 1, c))
        {
            var top = FirstNumAbove(r, c);
            formula = $"=SUMME({CellText.ColName(c)}{top}:{CellText.ColName(c)}{r - 1})";
        }
        else if (c > 1 && IsNum(r, c - 1))
        {
            var left = c - 1;
            while (left > 1 && IsNum(r, left - 1)) left--;
            formula = $"=SUMME({CellText.ColName(left)}{r}:{CellText.ColName(c - 1)}{r})";
        }
        Cells.BeginEdit(formula, caretMode: true);
    }

    int FirstNumAbove(int r, int c)
    {
        var top = r - 1;
        while (top > 1 && Ws.Cell(top - 1, c).Value.Type == XLDataType.Number) top--;
        return top;
    }

    void Functions_Click(object sender, RoutedEventArgs e)
    {
        var menu = new ContextMenu { PlacementTarget = (UIElement)sender, Placement = PlacementMode.Bottom };
        var more = new MenuItem { Header = "Weitere Funktionen" };
        var i = 0;
        foreach (var (de, _, hilfe) in FormulaLang.Functions)
        {
            if (de is "WAHR" or "FALSCH" or "PI") continue;
            var mi = new MenuItem { Header = de, ToolTip = hilfe };
            var name = de;
            mi.Click += (_, _) => InsertFunction(name);
            if (i++ < 14) menu.Items.Add(mi); else more.Items.Add(mi);
        }
        menu.Items.Add(new Separator());
        menu.Items.Add(more);
        menu.IsOpen = true;
    }

    void InsertFunction(string name)
    {
        if (Cells.IsEditing && Cells.EditorText.StartsWith('='))
        {
            Cells.BeginEdit(Cells.EditorText + name + "(", caretMode: true);
            return;
        }
        Cells.BeginEdit("=" + name + "(", caretMode: true);
    }

    // ================================================================ Zeilen, Spalten, Sortieren

    void RowsCols_Click(object sender, RoutedEventArgs e)
    {
        var menu = new ContextMenu { PlacementTarget = (UIElement)sender, Placement = PlacementMode.Bottom };
        void Add(string text, RoutedEventHandler h) { var mi = new MenuItem { Header = text }; mi.Click += h; menu.Items.Add(mi); }
        Add("Zeilen darüber einfügen", InsertRows_Click);
        Add("Spalten links einfügen", InsertCols_Click);
        menu.Items.Add(new Separator());
        Add("Zeilen löschen", DeleteRows_Click);
        Add("Spalten löschen", DeleteCols_Click);
        menu.Items.Add(new Separator());
        Add("Spaltenbreite an Inhalt anpassen", AutoFit_Click);
        Add("Ausgeblendete Zeilen/Spalten wieder anzeigen", Unhide_Click);
        menu.IsOpen = true;
    }

    void Structural(Action a)
    {
        Cells.CommitEdit(0, 0);
        PushUndo();
        try { a(); }
        catch (Exception ex) { Ui.Error(this, "Das ging leider nicht:\n\n" + ex.Message); }
        AfterChange();
        Cells.Focus();
    }

    void InsertRows_Click(object sender, RoutedEventArgs e) =>
        Structural(() => Ws.Row(Cells.SelTop).InsertRowsAbove(Cells.WholeColumns ? 1 : Cells.SelBottom - Cells.SelTop + 1));

    void InsertCols_Click(object sender, RoutedEventArgs e) =>
        Structural(() => Ws.Column(Cells.SelLeft).InsertColumnsBefore(Cells.WholeRows ? 1 : Cells.SelRight - Cells.SelLeft + 1));

    void DeleteRows_Click(object sender, RoutedEventArgs e)
    {
        if (Cells.WholeColumns) return;
        Structural(() => Ws.Rows(Cells.SelTop, Cells.SelBottom).Delete());
    }

    void DeleteCols_Click(object sender, RoutedEventArgs e)
    {
        if (Cells.WholeRows) return;
        Structural(() => Ws.Columns(Cells.SelLeft, Cells.SelRight).Delete());
    }

    void Unhide_Click(object sender, RoutedEventArgs e) => Structural(() =>
    {
        foreach (var r in Ws.RowsUsed(XLCellsUsedOptions.All)) r.Unhide();
        foreach (var c in Ws.ColumnsUsed(XLCellsUsedOptions.All)) c.Unhide();
        var lastC = Ws.LastColumnUsed()?.ColumnNumber() ?? 1;
        for (var c = 1; c <= lastC; c++) Ws.Column(c).Unhide();
    });

    void AutoFit_Click(object sender, RoutedEventArgs e)
    {
        for (var c = Cells.SelLeft; c <= Math.Min(Cells.SelRight, Ws.LastColumnUsed()?.ColumnNumber() ?? 1); c++) Cells.AutoFitColumn(c);
    }

    void ClearContents_Click(object sender, RoutedEventArgs e) => Cells.ClearContents();

    void ClearFormats_Click(object sender, RoutedEventArgs e)
    {
        var range = Cells.SelectedRange();
        if (range != null) Structural(() => range.Clear(XLClearOptions.AllFormats));
    }

    void FillDown_Click(object sender, RoutedEventArgs e) => Cells.FillDown();

    void Sort_Click(object sender, RoutedEventArgs e)
    {
        var menu = new ContextMenu { PlacementTarget = (UIElement)sender, Placement = PlacementMode.Bottom };
        var colName = CellText.ColName(Cells.Active.C);
        var a = new MenuItem { Header = $"Nach Spalte {colName} sortieren: A → Z, 1 → 9" };
        a.Click += (_, _) => Sort(XLSortOrder.Ascending);
        var z = new MenuItem { Header = $"Nach Spalte {colName} sortieren: Z → A, 9 → 1" };
        z.Click += (_, _) => Sort(XLSortOrder.Descending);
        menu.Items.Add(a);
        menu.Items.Add(z);
        menu.IsOpen = true;
    }

    void Sort(XLSortOrder order)
    {
        Cells.CommitEdit(0, 0);
        IXLRange? range;
        if (!Cells.IsSingleCell) range = Cells.SelectedRange();
        else
        {
            range = Ws.Cell(Cells.Active.R, Cells.Active.C).CurrentRegion;
            if (range == null || range.Cells().Count() <= 1) { Ui.Info(this, "Bitte klicken Sie in eine Tabelle mit Daten (oder markieren Sie den Bereich, der sortiert werden soll)."); return; }
        }
        if (range == null) return;
        var first = range.FirstRow();
        var hasHeader = first.Cells().All(c => c.IsEmpty() || c.Value.Type == XLDataType.Text) &&
                        range.RowCount() > 1 && range.Row(2).Cells().Any(c => c.Value.Type != XLDataType.Text && !c.IsEmpty())
                        || first.Cells().Any(c => c.Style.Font.Bold) && range.RowCount() > 1 && !range.Row(2).Cells().Any(c => c.Style.Font.Bold);
        var data = hasHeader && range.RowCount() > 1
            ? Ws.Range(range.FirstRow().RowNumber() + 1, range.FirstColumn().ColumnNumber(), range.LastRow().RowNumber(), range.LastColumn().ColumnNumber())
            : range;
        var colInRange = Cells.Active.C - data.FirstColumn().ColumnNumber() + 1;
        if (colInRange < 1 || colInRange > data.ColumnCount()) colInRange = 1;
        Structural(() => data.Sort(colInRange, order, false, true));
    }

    // ================================================================ Blätter

    void BuildTabs()
    {
        SheetTabs.Children.Clear();
        var current = CurrentSheetIndex;
        foreach (var ws in _wb.Worksheets)
        {
            var idx = ws.Position - 1;
            var b = new Button
            {
                Content = ws.Name, Margin = new Thickness(0, 0, 3, 0), Padding = new Thickness(14, 4, 14, 4),
                Style = (Style)FindResource(idx == current ? "Outline" : "Ghost"),
                FontWeight = idx == current ? FontWeights.SemiBold : FontWeights.Normal,
                Foreground = (Brush)FindResource(idx == current ? "AccentDark" : "InkSoft")
            };
            if (ws.Visibility != XLWorksheetVisibility.Visible) continue;
            b.Click += (_, _) => { Cells.CommitEdit(0, 0); ShowSheet(idx); };
            b.MouseDoubleClick += (_, _) => RenameSheet(idx);
            var menu = new ContextMenu();
            var ren = new MenuItem { Header = "Umbenennen" }; ren.Click += (_, _) => RenameSheet(idx);
            var del = new MenuItem { Header = "Löschen", IsEnabled = _wb.Worksheets.Count > 1 }; del.Click += (_, _) => DeleteSheet(idx);
            var copy = new MenuItem { Header = "Kopie anlegen" }; copy.Click += (_, _) => CopySheet(idx);
            menu.Items.Add(ren); menu.Items.Add(copy); menu.Items.Add(del);
            b.ContextMenu = menu;
            SheetTabs.Children.Add(b);
        }
        var add = new Button { Tag = "", Style = (Style)FindResource("Ghost"), Padding = new Thickness(8, 4, 8, 4), ToolTip = "Neues Blatt" };
        add.Click += (_, _) => AddSheet();
        SheetTabs.Children.Add(add);
    }

    string UniqueSheetName(string baseName)
    {
        bool Taken(string n) => _wb.Worksheets.Any(w => w.Name.Equals(n, StringComparison.OrdinalIgnoreCase));
        if (baseName != "Tabelle" && !Taken(baseName)) return baseName;
        for (var i = baseName == "Tabelle" ? 1 : 2; ; i++)
            if (!Taken(baseName + (baseName == "Tabelle" ? "" : " ") + i)) return baseName + (baseName == "Tabelle" ? "" : " ") + i;
    }

    void AddSheet()
    {
        Cells.CommitEdit(0, 0);
        PushUndo();
        var ws = _wb.AddWorksheet(UniqueSheetName("Tabelle"));
        AfterChange();
        ShowSheet(ws.Position - 1);
    }

    void CopySheet(int idx)
    {
        PushUndo();
        var src = _wb.Worksheet(idx + 1);
        var name = src.Name.Length > 24 ? src.Name[..24] : src.Name;
        var copy = src.CopyTo(UniqueSheetName(name + " (Kopie)"), idx + 2);
        AfterChange();
        ShowSheet(copy.Position - 1);
    }

    void RenameSheet(int idx)
    {
        var ws = _wb.Worksheet(idx + 1);
        var name = Ui.Input(this, "Blatt umbenennen", "Neuer Name für das Blatt:", ws.Name)?.Trim();
        if (string.IsNullOrEmpty(name) || name == ws.Name) return;
        if (name.IndexOfAny(new[] { ':', '\\', '/', '?', '*', '[', ']' }) >= 0 || name.Length > 31)
        {
            Ui.Error(this, "Der Name darf höchstens 31 Zeichen lang sein und keines dieser Zeichen enthalten:  : \\ / ? * [ ]");
            return;
        }
        if (_wb.Worksheets.Any(w => w != ws && w.Name.Equals(name, StringComparison.OrdinalIgnoreCase)))
        {
            Ui.Error(this, "Es gibt schon ein Blatt mit diesem Namen.");
            return;
        }
        PushUndo();
        ws.Name = name;
        AfterChange();
        BuildTabs();
    }

    void DeleteSheet(int idx)
    {
        if (_wb.Worksheets.Count <= 1) return;
        var ws = _wb.Worksheet(idx + 1);
        if (!ws.IsEmpty() && !Ui.Confirm(this, $"Das Blatt „{ws.Name}“ mit allen Inhalten löschen?\n\n(Mit „Rückgängig“ können Sie es zurückholen.)")) return;
        PushUndo();
        ws.Delete();
        AfterChange();
        ShowSheet(Math.Max(0, idx - 1));
    }

    // ================================================================ Suchen

    void Find_Click(object sender, RoutedEventArgs e)
    {
        Cells.CommitEdit(0, 0);
        FindPanel.Visibility = Visibility.Visible;
        FindBox.Focus();
        FindBox.SelectAll();
    }

    void FindClose_Click(object sender, RoutedEventArgs e)
    {
        FindPanel.Visibility = Visibility.Collapsed;
        Cells.Focus();
    }

    void FindBox_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter) { FindNext_Click(sender, e); e.Handled = true; }
        else if (e.Key == Key.Escape) { FindClose_Click(sender, e); e.Handled = true; }
    }

    void FindNext_Click(object sender, RoutedEventArgs e)
    {
        var q = FindBox.Text.Trim();
        if (q.Length == 0) return;
        // Ab der aktuellen Zelle zeilenweise weitersuchen, dann in den anderen Blättern
        var sheets = _wb.Worksheets.ToList();
        var start = CurrentSheetIndex;
        for (var k = 0; k <= sheets.Count; k++)
        {
            var ws = sheets[(start + k) % sheets.Count];
            var cells = ws.CellsUsed().OrderBy(c => c.Address.RowNumber).ThenBy(c => c.Address.ColumnNumber).ToList();
            foreach (var c in cells)
            {
                if (k == 0 && (c.Address.RowNumber < Cells.Active.R || (c.Address.RowNumber == Cells.Active.R && c.Address.ColumnNumber <= Cells.Active.C))) continue;
                if (k == sheets.Count && (c.Address.RowNumber > Cells.Active.R || (c.Address.RowNumber == Cells.Active.R && c.Address.ColumnNumber > Cells.Active.C))) break;
                var text = CellText.Display(c, out _);
                if (text.Contains(q, StringComparison.CurrentCultureIgnoreCase) || (c.HasFormula && c.FormulaA1.Contains(q, StringComparison.OrdinalIgnoreCase)))
                {
                    if (ws.Position - 1 != CurrentSheetIndex) ShowSheet(ws.Position - 1);
                    Cells.Select(c.Address.RowNumber, c.Address.ColumnNumber, c.Address.RowNumber, c.Address.ColumnNumber);
                    Cells.EnsureVisible(c.Address.RowNumber, c.Address.ColumnNumber);
                    return;
                }
            }
        }
        Ui.Info(this, $"„{q}“ wurde nicht gefunden.");
    }

    // ================================================================ Hinweisleiste

    void ShowInfo(string text) { InfoText.Text = text; InfoBar.Visibility = Visibility.Visible; }
    void HideInfo() => InfoBar.Visibility = Visibility.Collapsed;
    void InfoClose_Click(object sender, RoutedEventArgs e) => HideInfo();

    // ================================================================ Drucken

    void Print_Click(object sender, RoutedEventArgs e) => Print(false);
    void Pdf_Click(object sender, RoutedEventArgs e) => Print(true);

    void Print(bool pdf)
    {
        Cells.CommitEdit(0, 0);
        var range = !Cells.IsSingleCell ? Cells.SelectedRange() : Ws.RangeUsed(XLCellsUsedOptions.All);
        if (range == null || range.IsEmpty(XLCellsUsedOptions.All)) { Ui.Info(this, "Das Blatt ist leer – es gibt nichts zu drucken."); return; }
        try
        {
            var doc = SheetPrint.Build(Ws, range, (_path == null ? "Neue Tabelle" : Path.GetFileNameWithoutExtension(_path)) +
                (_wb.Worksheets.Count > 1 ? " – " + Ws.Name : ""), out var landscape);
            PrintHelper.Print(this, doc, Title, pdf, landscape);
        }
        catch (Exception ex) { Ui.Error(this, "Drucken war nicht möglich:\n\n" + ex.Message); }
    }
}
