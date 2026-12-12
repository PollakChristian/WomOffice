using System.ComponentModel;
using System.Globalization;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Threading;
using Microsoft.Win32;

namespace WomOffice.Text;

public partial class TextWindow : Window
{
    static readonly CultureInfo De = new("de-DE");
    static readonly string[] TopFonts = { "Calibri", "Aptos", "Arial", "Cambria", "Times New Roman", "Georgia", "Verdana", "Segoe UI", "Comic Sans MS", "Courier New" };
    static readonly double[] Sizes = { 8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72 };
    public const double DefaultSizePt = 11;
    public static readonly double ParaAfter = Units.PtToDip(8);

    string? _path;          // aktuelle Datei
    string? _sourceDocx;    // Original-.docx, deren Kopf-/Fußzeilen und Vorlagen beim Speichern erhalten bleiben
    PageSetup _page = new();
    bool _dirty, _loading, _updatingUi;
    double _zoom = 1;
    readonly DispatcherTimer _statusTimer;

    public TextWindow(string? file)
    {
        InitializeComponent();
        Icon = Ui.AppIcon(false);
        Ui.FitToScreen(this, maximize: true);
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

        var installed = Fonts.SystemFontFamilies.Select(f => f.Source).ToHashSet(StringComparer.OrdinalIgnoreCase);
        foreach (var f in TopFonts.Where(installed.Contains)) FontBox.Items.Add(f);
        FontBox.Items.Add(new Separator());
        foreach (var f in installed.Except(TopFonts).OrderBy(x => x)) FontBox.Items.Add(f);
        foreach (var s in Sizes) SizeBox.Items.Add(s.ToString(De));

        _statusTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(500) };
        _statusTimer.Tick += (_, _) => { _statusTimer.Stop(); UpdateStatus(); };

        Editor.Language = XmlLanguage.GetLanguage("de-DE");
        PreviewKeyDown += Window_PreviewKeyDown;
        Scroller.PreviewMouseWheel += Scroller_PreviewMouseWheel;
        Closing += Window_Closing;
        SetZoom(Settings.Current.ZoomText);

        NewDocument();
        Loaded += (_, _) => Editor.Focus();
        if (file != null) Dispatcher.BeginInvoke(() => OpenFile(file));
    }

    // ================================================================ Dokument

    static FlowDocument EmptyDocument()
    {
        var doc = new FlowDocument
        {
            FontFamily = new FontFamily("Calibri"),
            FontSize = Units.PtToDip(DefaultSizePt),
            TextAlignment = TextAlignment.Left,
        };
        doc.Blocks.Add(new Paragraph { Margin = new Thickness(0, 0, 0, ParaAfter) });
        return doc;
    }

    void SetDocument(FlowDocument doc, PageSetup page)
    {
        _loading = true;
        _page = page;
        // Seitenränder als Innenabstand des Eingabefelds – so beginnt der Cursor wie in Word mit Abstand zum Blattrand
        doc.PagePadding = new Thickness(0);
        doc.Language = XmlLanguage.GetLanguage("de-DE");
        doc.TextAlignment = TextAlignment.Left;
        MarkPageBreaks(doc.Blocks);
        Editor.Document = doc;
        doc.PagePadding = new Thickness(0);
        Editor.Padding = page.Padding;
        PageBorder.Width = page.Width;
        Editor.MinHeight = page.Height;
        Editor.CaretPosition = doc.ContentStart.GetInsertionPosition(LogicalDirection.Forward);
        Editor.Focus();
        _loading = false;
        _dirty = false;
        UpdateTitle();
        UpdateToolbar();
        UpdateStatus();
        Scroller.ScrollToTop();
    }

    void NewDocument()
    {
        _path = null;
        _sourceDocx = null;
        HideInfo();
        SetDocument(EmptyDocument(), new PageSetup());
    }

    void UpdateTitle()
    {
        var name = _path == null ? "Neues Dokument" : Path.GetFileName(_path);
        DocTitle.Text = name + (_dirty ? "  •  geändert" : "");
        Title = name + " – WomText " + Aktualisierung.AktuellText;
    }

    bool IsEmptyDocument()
    {
        var text = new TextRange(Editor.Document.ContentStart, Editor.Document.ContentEnd).Text;
        return string.IsNullOrWhiteSpace(text) && !Editor.Document.Blocks.Any(b => b is Table or List);
    }

    bool ConfirmDiscard()
    {
        if (!_dirty || IsEmptyDocument()) return true;
        var r = Ui.AskSave(this, _path == null ? "Neues Dokument" : Path.GetFileName(_path));
        if (r == MessageBoxResult.Cancel) return false;
        if (r == MessageBoxResult.Yes) return Save(false);
        return true;
    }

    void New_Click(object sender, RoutedEventArgs e)
    {
        if (!ConfirmDiscard()) return;
        NewDocument();
    }

    void Letter_Click(object sender, RoutedEventArgs e)
    {
        if (!ConfirmDiscard()) return;
        var dlg = new LetterWindow { Owner = this };
        if (dlg.ShowDialog() != true) return;
        _path = null;
        _sourceDocx = null;
        HideInfo();
        var (doc, page) = Letter.Build(dlg.Data);
        SetDocument(doc, page);
        Letter.SelectBodyPlaceholder(Editor);
    }

    // ================================================================ Öffnen

    void Open_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFileDialog
        {
            Filter = "Dokumente (*.docx;*.rtf;*.txt)|*.docx;*.docm;*.dotx;*.rtf;*.txt|Word-Dokumente (*.docx)|*.docx;*.docm;*.dotx|Rich Text (*.rtf)|*.rtf|Textdateien (*.txt)|*.txt|Alle Dateien|*.*",
            Title = "Dokument öffnen"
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
        if (ext is ".doc" or ".odt" or ".pages" or ".wps")
        {
            Ui.Error(this, $"Das Format „{ext}“ kann WomText leider nicht öffnen.\n\n" +
                "Tipp: Öffnen Sie die Datei einmal in Word oder LibreOffice und speichern Sie sie als „Word-Dokument (.docx)“.");
            return;
        }
        try
        {
            Mouse.OverrideCursor = Cursors.Wait;
            HideInfo();
            FlowDocument doc;
            var page = new PageSetup();
            List<string> unsupported = new();
            switch (ext)
            {
                case ".rtf":
                    doc = EmptyDocument();
                    using (var fs = new MemoryStream(File.ReadAllBytes(file)))
                        new TextRange(doc.ContentStart, doc.ContentEnd).Load(fs, DataFormats.Rtf);
                    break;
                case ".txt":
                case ".text":
                case ".log":
                case ".csv":
                case ".md":
                    doc = PlainText(ReadText(file));
                    break;
                default:
                    doc = DocxReader.Load(file, out var reader);
                    page = reader.Page;
                    unsupported = reader.Unsupported;
                    break;
            }
            // Vorlagen (.dotx) und Makro-Dokumente (.docm) als neues Dokument behandeln
            var asNew = ext is ".dotx" or ".docm";
            _path = asNew ? null : file;
            _sourceDocx = ext == ".docx" ? file : null;
            SetDocument(doc, page);
            if (!asNew) Settings.Current.AddRecent(file);
            if (unsupported.Count > 0)
                ShowInfo("Hinweis: Dieses Dokument enthält " + string.Join(", ", unsupported) +
                    ". WomText kann das nicht vollständig darstellen. Wenn Sie wichtige Inhalte nicht sehen, speichern Sie Änderungen am besten mit „Speichern unter“ unter einem neuen Namen.");
            else if (ext == ".docm") ShowInfo("Dieses Dokument enthält Makros. Sie werden nicht ausgeführt und beim Speichern (als .docx) nicht übernommen.");
        }
        catch (Exception ex)
        {
            Ui.Error(this, "Die Datei konnte nicht geöffnet werden:\n\n" + ex.Message +
                (ex is IOException ? "\n\nIst sie vielleicht noch in einem anderen Programm geöffnet?" : ""));
        }
        finally { Mouse.OverrideCursor = null; }
    }

    static string ReadText(string file)
    {
        var bytes = File.ReadAllBytes(file);
        try { return new UTF8Encoding(false, true).GetString(bytes).TrimStart('\ufeff'); }
        catch (DecoderFallbackException) { return Encoding.GetEncoding(1252).GetString(bytes); }
    }

    static FlowDocument PlainText(string text)
    {
        var doc = EmptyDocument();
        doc.Blocks.Clear();
        foreach (var line in text.Replace("\r\n", "\n").Split('\n'))
            doc.Blocks.Add(new Paragraph(new Run(line)) { Margin = new Thickness(0) });
        if (doc.Blocks.Count == 0) doc.Blocks.Add(new Paragraph());
        return doc;
    }

    // ================================================================ Speichern

    void Save_Click(object sender, RoutedEventArgs e) => Save(false);
    void SaveAs_Click(object sender, RoutedEventArgs e) => Save(true);

    bool Save(bool askName)
    {
        var path = _path;
        var ext = path == null ? "" : Path.GetExtension(path).ToLowerInvariant();
        if (askName || path == null || ext is not (".docx" or ".rtf" or ".txt"))
        {
            var dlg = new SaveFileDialog
            {
                Filter = "Word-Dokument (*.docx)|*.docx|Rich Text (*.rtf)|*.rtf|Nur Text (*.txt)|*.txt",
                FileName = path == null ? SuggestName() : Path.GetFileNameWithoutExtension(path),
                Title = "Dokument speichern", AddExtension = true, DefaultExt = ".docx",
                FilterIndex = ext == ".rtf" ? 2 : ext == ".txt" ? 3 : 1
            };
            if (path != null && Directory.Exists(Path.GetDirectoryName(path))) dlg.InitialDirectory = Path.GetDirectoryName(path);
            if (dlg.ShowDialog(this) != true) return false;
            path = dlg.FileName;
            ext = Path.GetExtension(path).ToLowerInvariant();
        }
        if (ext == ".txt" && !Ui.Confirm(this, "Als reiner Text gehen alle Formatierungen, Bilder und Tabellen verloren. Trotzdem so speichern?"))
            return false;
        try
        {
            Mouse.OverrideCursor = Cursors.Wait;
            var doc = Editor.Document;
            switch (ext)
            {
                case ".rtf":
                    using (var ms = new MemoryStream())
                    {
                        new TextRange(doc.ContentStart, doc.ContentEnd).Save(ms, DataFormats.Rtf);
                        WriteAtomic(path!, ms.ToArray());
                    }
                    break;
                case ".txt":
                    WriteAtomic(path!, new UTF8Encoding(true).GetBytes(new TextRange(doc.ContentStart, doc.ContentEnd).Text));
                    break;
                default:
                    UnmarkPageBreaks(doc.Blocks);
                    try { DocxWriter.Save(doc, _page, path!, _sourceDocx); }
                    finally { MarkPageBreaks(doc.Blocks); }
                    _sourceDocx = path;
                    break;
            }
            _path = path;
            _dirty = false;
            UpdateTitle();
            Settings.Current.AddRecent(path!);
            return true;
        }
        catch (Exception ex)
        {
            Ui.Error(this, "Speichern war nicht möglich:\n\n" + ex.Message +
                (ex is IOException or UnauthorizedAccessException ? "\n\nIst die Datei vielleicht noch in einem anderen Programm (z. B. Word) geöffnet?" : ""));
            return false;
        }
        finally { Mouse.OverrideCursor = null; }
    }

    static void WriteAtomic(string path, byte[] data)
    {
        var tmp = path + ".wom-tmp";
        File.WriteAllBytes(tmp, data);
        File.Move(tmp, path, true);
    }

    /// <summary>Dateiname aus dem Betreff (bei Briefen) oder der ersten Zeile vorschlagen.</summary>
    string SuggestName()
    {
        static string T(Paragraph p) => new TextRange(p.ContentStart, p.ContentEnd).Text.Trim();
        var subject = AllParagraphs(Editor.Document.Blocks).FirstOrDefault(p => (p.Tag as ParaTag)?.Style == Letter.SubjectTag);
        var name = subject != null ? T(subject) : AllParagraphs(Editor.Document.Blocks).Select(T).FirstOrDefault(t => t.Length > 2) ?? "Dokument";
        foreach (var ch in Path.GetInvalidFileNameChars()) name = name.Replace(ch, ' ');
        name = name.Trim();
        return name.Length > 60 ? name[..60].Trim() : name.Length == 0 ? "Dokument" : name;
    }

    void Window_Closing(object? sender, CancelEventArgs e)
    {
        if (!ConfirmDiscard()) { e.Cancel = true; return; }
        Settings.Current.ZoomText = _zoom;
        Settings.Current.Save();
    }

    // ================================================================ Drucken

    void Print_Click(object sender, RoutedEventArgs e) => Print(false);
    void Pdf_Click(object sender, RoutedEventArgs e) => Print(true);

    void Print(bool pdf)
    {
        try
        {
            var copy = CloneForPrint();
            PrintHelper.Print(this, copy, Title, pdf, _page.Width > _page.Height);
        }
        catch (Exception ex) { Ui.Error(this, "Drucken war nicht möglich:\n\n" + ex.Message); }
    }

    FlowDocument CloneForPrint()
    {
        var src = Editor.Document;
        var copy = new FlowDocument();
        UnmarkPageBreaks(src.Blocks);
        try
        {
            using var ms = new MemoryStream();
            new TextRange(src.ContentStart, src.ContentEnd).Save(ms, DataFormats.XamlPackage);
            ms.Position = 0;
            new TextRange(copy.ContentStart, copy.ContentEnd).Load(ms, DataFormats.XamlPackage);
        }
        finally { MarkPageBreaks(src.Blocks); }
        copy.FontFamily = src.FontFamily;
        copy.FontSize = src.FontSize;
        copy.PageWidth = _page.Width;
        copy.PageHeight = _page.Height;
        copy.PagePadding = _page.Padding;
        copy.ColumnWidth = _page.Width;
        copy.ColumnGap = 0;
        copy.TextAlignment = TextAlignment.Left;
        return copy;
    }

    // ================================================================ Seitenumbrüche sichtbar machen

    static readonly Brush BreakBrush = new SolidColorBrush(Color.FromRgb(0x9F, 0xB3, 0xC8));

    static void MarkPageBreaks(BlockCollection blocks)
    {
        foreach (var p in AllParagraphs(blocks))
        {
            if (p.BreakPageBefore)
            {
                p.BorderBrush = BreakBrush;
                p.BorderThickness = new Thickness(0, 1, 0, 0);
                p.Padding = new Thickness(0, 8, 0, 0);
                p.ToolTip = "Ab hier beginnt eine neue Seite";
            }
        }
    }

    static void UnmarkPageBreaks(BlockCollection blocks)
    {
        foreach (var p in AllParagraphs(blocks))
        {
            p.ClearValue(Block.BorderBrushProperty);
            p.ClearValue(Block.BorderThicknessProperty);
            p.ClearValue(Block.PaddingProperty);
            p.ClearValue(FrameworkContentElement.ToolTipProperty);
        }
    }

    public static IEnumerable<Paragraph> AllParagraphs(BlockCollection blocks)
    {
        foreach (var b in blocks.ToList())
        {
            switch (b)
            {
                case Paragraph p: yield return p; break;
                case List l:
                    foreach (var li in l.ListItems.ToList())
                        foreach (var p in AllParagraphs(li.Blocks)) yield return p;
                    break;
                case Table t:
                    foreach (var g in t.RowGroups)
                        foreach (var r in g.Rows)
                            foreach (var c in r.Cells)
                                foreach (var p in AllParagraphs(c.Blocks)) yield return p;
                    break;
                case Section s:
                    foreach (var p in AllParagraphs(s.Blocks)) yield return p;
                    break;
            }
        }
    }

    // ================================================================ Status / Werkzeugleiste

    void Editor_TextChanged(object sender, TextChangedEventArgs e)
    {
        if (_loading) return;
        if (!_dirty) { _dirty = true; UpdateTitle(); }
        _statusTimer.Stop();
        _statusTimer.Start();
    }

    void UpdateStatus()
    {
        var text = new TextRange(Editor.Document.ContentStart, Editor.Document.ContentEnd).Text;
        var words = System.Text.RegularExpressions.Regex.Matches(text, @"[\p{L}\p{N}][\p{L}\p{N}\-'’.]*").Count;
        var chars = text.Count(c => !char.IsControl(c));
        var contentH = _page.Height - _page.Top - _page.Bottom;
        var used = Math.Max(0, Editor.ActualHeight - _page.Top - _page.Bottom);
        var breaks = AllParagraphs(Editor.Document.Blocks).Count(p => p.BreakPageBefore);
        var pages = Math.Max(1, (int)Math.Ceiling((used - 2) / contentH) + breaks / 2);
        StatusText.Text = $"Seiten: ca. {pages}     Wörter: {words:N0}     Zeichen: {chars:N0}";
    }

    void Editor_SelectionChanged(object sender, RoutedEventArgs e) => UpdateToolbar();

    void UpdateToolbar()
    {
        _updatingUi = true;
        try
        {
            var sel = Editor.Selection;
            BoldBtn.IsChecked = sel.GetPropertyValue(TextElement.FontWeightProperty) is FontWeight fw && fw >= FontWeights.SemiBold;
            ItalicBtn.IsChecked = sel.GetPropertyValue(TextElement.FontStyleProperty) is FontStyle fs && fs != FontStyles.Normal;
            UnderBtn.IsChecked = sel.GetPropertyValue(Inline.TextDecorationsProperty) is TextDecorationCollection td &&
                                 td.Any(d => d.Location == TextDecorationLocation.Underline);
            FontBox.Text = sel.GetPropertyValue(TextElement.FontFamilyProperty) is FontFamily ff ? ff.Source.Split(',')[0].Trim() : "";
            SizeBox.Text = sel.GetPropertyValue(TextElement.FontSizeProperty) is double d
                ? (Math.Round(Units.DipToPt(d) * 2) / 2).ToString(De) : "";
            var al = sel.GetPropertyValue(Paragraph.TextAlignmentProperty);
            AlignLeftBtn.IsChecked = al is TextAlignment.Left;
            AlignCenterBtn.IsChecked = al is TextAlignment.Center;
            AlignRightBtn.IsChecked = al is TextAlignment.Right;
            AlignJustBtn.IsChecked = al is TextAlignment.Justify;
            var style = (Editor.CaretPosition.Paragraph?.Tag as ParaTag)?.Style ?? "";
            StyleBox.SelectedItem = StyleBox.Items.OfType<ComboBoxItem>().FirstOrDefault(i => (string)i.Tag == style) ?? StyleBox.Items[0];
        }
        catch { }
        finally { _updatingUi = false; }
    }

    // ================================================================ Tastatur

    void Window_PreviewKeyDown(object sender, KeyEventArgs e)
    {
        var ctrl = Keyboard.Modifiers.HasFlag(ModifierKeys.Control);
        if (e.Key == Key.Escape && FindPanel.Visibility == Visibility.Visible) { FindClose_Click(this, e); e.Handled = true; return; }
        if (!ctrl) return;
        switch (e.Key)
        {
            case Key.S: Save(Keyboard.Modifiers.HasFlag(ModifierKeys.Shift)); break;
            case Key.O: Open_Click(this, e); break;
            case Key.N: New_Click(this, e); break;
            case Key.P: Print_Click(this, e); break;
            case Key.F: case Key.H: Find_Click(this, e); break;
            case Key.Enter when Editor.IsKeyboardFocusWithin: PageBreak_Click(this, e); break;
            case Key.Add: case Key.OemPlus: SetZoom(_zoom + 0.1); break;
            case Key.Subtract: case Key.OemMinus: SetZoom(_zoom - 0.1); break;
            default: return;
        }
        e.Handled = true;
    }

    void Scroller_PreviewMouseWheel(object sender, MouseWheelEventArgs e)
    {
        if (!Keyboard.Modifiers.HasFlag(ModifierKeys.Control)) return;
        SetZoom(_zoom + (e.Delta > 0 ? 0.1 : -0.1));
        e.Handled = true;
    }

    void SetZoom(double z)
    {
        _zoom = Math.Clamp(Math.Round(z * 10) / 10, 0.5, 3);
        PageBorder.LayoutTransform = new ScaleTransform(_zoom, _zoom);
        ZoomText.Text = $"{_zoom * 100:0} %";
    }

    void ZoomIn_Click(object sender, RoutedEventArgs e) => SetZoom(_zoom + 0.1);
    void ZoomOut_Click(object sender, RoutedEventArgs e) => SetZoom(_zoom - 0.1);

    // ================================================================ Bearbeiten

    void Undo_Click(object sender, RoutedEventArgs e) { Editor.Undo(); Editor.Focus(); }
    void Redo_Click(object sender, RoutedEventArgs e) { Editor.Redo(); Editor.Focus(); }
    void Cut_Click(object sender, RoutedEventArgs e) { Editor.Cut(); Editor.Focus(); }
    void Copy_Click(object sender, RoutedEventArgs e) { Editor.Copy(); Editor.Focus(); }
    void Paste_Click(object sender, RoutedEventArgs e) { Editor.Paste(); Editor.Focus(); }

    void Apply(DependencyProperty prop, object value)
    {
        if (_updatingUi) return;
        Editor.Selection.ApplyPropertyValue(prop, value);
        Editor.Focus();
        UpdateToolbar();
    }

    void Bold_Click(object sender, RoutedEventArgs e) { EditingCommands.ToggleBold.Execute(null, Editor); Editor.Focus(); UpdateToolbar(); }
    void Italic_Click(object sender, RoutedEventArgs e) { EditingCommands.ToggleItalic.Execute(null, Editor); Editor.Focus(); UpdateToolbar(); }
    void Underline_Click(object sender, RoutedEventArgs e) { EditingCommands.ToggleUnderline.Execute(null, Editor); Editor.Focus(); UpdateToolbar(); }

    void AlignLeft_Click(object sender, RoutedEventArgs e) => Apply(Paragraph.TextAlignmentProperty, TextAlignment.Left);
    void AlignCenter_Click(object sender, RoutedEventArgs e) => Apply(Paragraph.TextAlignmentProperty, TextAlignment.Center);
    void AlignRight_Click(object sender, RoutedEventArgs e) => Apply(Paragraph.TextAlignmentProperty, TextAlignment.Right);
    void AlignJustify_Click(object sender, RoutedEventArgs e) => Apply(Paragraph.TextAlignmentProperty, TextAlignment.Justify);

    void Bullets_Click(object sender, RoutedEventArgs e) { EditingCommands.ToggleBullets.Execute(null, Editor); Editor.Focus(); }
    void Numbering_Click(object sender, RoutedEventArgs e) { EditingCommands.ToggleNumbering.Execute(null, Editor); Editor.Focus(); }
    void Indent_Click(object sender, RoutedEventArgs e) { EditingCommands.IncreaseIndentation.Execute(null, Editor); Editor.Focus(); }
    void Outdent_Click(object sender, RoutedEventArgs e) { EditingCommands.DecreaseIndentation.Execute(null, Editor); Editor.Focus(); }

    void FontBox_Changed(object sender, SelectionChangedEventArgs e)
    {
        if (FontBox.SelectedItem is string f) Apply(TextElement.FontFamilyProperty, new FontFamily(f));
    }

    void FontBox_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter && FontBox.Text.Trim().Length > 0) Apply(TextElement.FontFamilyProperty, new FontFamily(FontBox.Text.Trim()));
    }

    void SizeBox_Changed(object sender, SelectionChangedEventArgs e)
    {
        if (SizeBox.SelectedItem is string t && double.TryParse(t, NumberStyles.Float, De, out var pt))
            Apply(TextElement.FontSizeProperty, Units.PtToDip(pt));
    }

    void SizeBox_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter && double.TryParse(SizeBox.Text, NumberStyles.Float, De, out var pt) && pt is >= 4 and <= 400)
            Apply(TextElement.FontSizeProperty, Units.PtToDip(pt));
    }

    void FontColor_Click(object sender, RoutedEventArgs e) =>
        Ui.PickColor(FontColorBtn, "Automatisch (Schwarz)", c => Apply(TextElement.ForegroundProperty, new SolidColorBrush(c ?? Colors.Black)));

    void Marker_Click(object sender, RoutedEventArgs e)
    {
        // Textmarker-Farben wie in Word
        var popup = new ContextMenu { PlacementTarget = MarkerBtn, Placement = PlacementMode.Bottom };
        foreach (var (name, hex) in new[] { ("Gelb", "FFFF00"), ("Hellgrün", "00FF00"), ("Türkis", "00FFFF"), ("Rosa", "FF00FF"), ("Grau", "C0C0C0") })
        {
            DocxReader.TryColor(hex, out var col);
            var mi = new MenuItem { Header = name, Icon = new Border { Width = 16, Height = 12, Background = new SolidColorBrush(col), BorderBrush = Brushes.Gray, BorderThickness = new Thickness(0.5) } };
            mi.Click += (_, _) => Apply(TextElement.BackgroundProperty, new SolidColorBrush(col));
            popup.Items.Add(mi);
        }
        popup.Items.Add(new Separator());
        var none = new MenuItem { Header = "Kein Textmarker" };
        none.Click += (_, _) => Apply(TextElement.BackgroundProperty, null!);
        popup.Items.Add(none);
        popup.IsOpen = true;
    }

    IEnumerable<Paragraph> SelectedParagraphs()
    {
        var start = Editor.Selection.Start.Paragraph;
        var end = Editor.Selection.End.Paragraph ?? start;
        if (start == null) return Enumerable.Empty<Paragraph>();
        var all = AllParagraphs(Editor.Document.Blocks).ToList();
        int i = all.IndexOf(start), j = all.IndexOf(end!);
        if (i < 0) return new[] { start };
        if (j < i) j = i;
        return all.GetRange(i, j - i + 1);
    }

    void StyleBox_Changed(object sender, SelectionChangedEventArgs e)
    {
        if (_updatingUi || StyleBox.SelectedItem is not ComboBoxItem item) return;
        var key = (string)item.Tag;
        var baseSize = Units.PtToDip(DefaultSizePt);
        var (size, bold, color, before, after) = key switch
        {
            "Title" => (Units.PtToDip(26), false, Color.FromRgb(0x0E, 0x25, 0x46), 0.0, Units.PtToDip(6)),
            "Heading1" => (Units.PtToDip(16), true, Color.FromRgb(0x1F, 0x38, 0x64), Units.PtToDip(12), Units.PtToDip(4)),
            "Heading2" => (Units.PtToDip(13), true, Color.FromRgb(0x1F, 0x38, 0x64), Units.PtToDip(8), Units.PtToDip(4)),
            "Heading3" => (Units.PtToDip(12), true, Color.FromRgb(0x1F, 0x38, 0x64), Units.PtToDip(6), Units.PtToDip(2)),
            _ => (baseSize, false, Colors.Black, 0.0, ParaAfter)
        };
        Editor.BeginChange();
        try
        {
            foreach (var p in SelectedParagraphs())
            {
                var range = new TextRange(p.ContentStart, p.ContentEnd);
                range.ApplyPropertyValue(TextElement.FontSizeProperty, size);
                range.ApplyPropertyValue(TextElement.FontWeightProperty, bold ? FontWeights.Bold : FontWeights.Normal);
                range.ApplyPropertyValue(TextElement.ForegroundProperty, new SolidColorBrush(color));
                p.FontSize = size;
                p.FontWeight = bold ? FontWeights.Bold : FontWeights.Normal;
                p.Foreground = new SolidColorBrush(color);
                p.Margin = new Thickness(p.Margin.Left, before, p.Margin.Right, after);
                p.Tag = new ParaTag(key.Length == 0 ? null : key, (p.Tag as ParaTag)?.LineAuto);
            }
        }
        finally { Editor.EndChange(); }
        Editor.Focus();
    }

    void LineSpacing_Click(object sender, RoutedEventArgs e)
    {
        var menu = new ContextMenu { PlacementTarget = (UIElement)sender, Placement = PlacementMode.Bottom };
        foreach (var f in new[] { 1.0, 1.15, 1.5, 2.0 })
        {
            var mi = new MenuItem { Header = $"Zeilenabstand {f.ToString("0.0#", De)}" };
            mi.Click += (_, _) => SetLineSpacing(f);
            menu.Items.Add(mi);
        }
        menu.Items.Add(new Separator());
        var gap = new MenuItem { Header = "Abstand nach Absätzen ein/aus" };
        gap.Click += (_, _) =>
        {
            var ps = SelectedParagraphs().ToList();
            var on = ps.Any(p => p.Margin.Bottom < 1);
            Editor.BeginChange();
            foreach (var p in ps) p.Margin = new Thickness(p.Margin.Left, p.Margin.Top, p.Margin.Right, on ? ParaAfter : 0);
            Editor.EndChange();
        };
        menu.Items.Add(gap);
        menu.IsOpen = true;
    }

    void SetLineSpacing(double f)
    {
        Editor.BeginChange();
        try
        {
            foreach (var p in SelectedParagraphs())
            {
                if (f < 1.3)
                {
                    p.ClearValue(Paragraph.LineHeightProperty);
                    p.ClearValue(Paragraph.LineStackingStrategyProperty);
                }
                else
                {
                    p.LineHeight = p.FontSize * 1.17 * f;
                    p.LineStackingStrategy = LineStackingStrategy.BlockLineHeight;
                }
                p.Tag = new ParaTag((p.Tag as ParaTag)?.Style, f);
            }
        }
        finally { Editor.EndChange(); }
        Editor.Focus();
    }

    // ================================================================ Einfügen

    void Picture_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFileDialog { Filter = "Bilder (*.jpg;*.jpeg;*.png;*.gif;*.bmp)|*.jpg;*.jpeg;*.png;*.gif;*.bmp", Title = "Bild einfügen" };
        if (dlg.ShowDialog(this) != true) return;
        try
        {
            var bytes = File.ReadAllBytes(dlg.FileName);
            var img = ImageHelper.Create(bytes, null, null);
            if (img == null) { Ui.Error(this, "Dieses Bild kann nicht gelesen werden."); return; }
            var maxW = _page.Width - _page.Left - _page.Right;
            var maxH = (_page.Height - _page.Top - _page.Bottom) * 0.6;
            var k = Math.Min(1, Math.Min(maxW / img.Width, maxH / img.Height));
            img.Width *= k;
            img.Height *= k;
            Editor.BeginChange();
            if (!Editor.Selection.IsEmpty) Editor.Selection.Text = "";
            var pos = Editor.CaretPosition.GetInsertionPosition(LogicalDirection.Forward);
            var ui = new InlineUIContainer(img, pos) { BaselineAlignment = BaselineAlignment.Bottom };
            Editor.CaretPosition = ui.ElementEnd;
            Editor.EndChange();
            Editor.Focus();
        }
        catch (Exception ex) { Ui.Error(this, "Das Bild konnte nicht eingefügt werden:\n\n" + ex.Message); }
    }

    void Table_Click(object sender, RoutedEventArgs e)
    {
        // Rasterauswahl wie in Word: mit der Maus Zeilen × Spalten wählen
        const int rows = 8, cols = 8;
        var popup = new Popup { PlacementTarget = TableBtn, Placement = PlacementMode.Bottom, StaysOpen = false, AllowsTransparency = true };
        var label = new TextBlock { Text = "Tabelle einfügen", Margin = new Thickness(2, 0, 0, 6), Foreground = (Brush)FindResource("InkSoft") };
        var grid = new UniformGrid { Rows = rows, Columns = cols };
        var cells = new Border[rows, cols];
        for (var r = 0; r < rows; r++)
            for (var c = 0; c < cols; c++)
            {
                var rr = r; var cc = c;
                var b = new Border { Width = 18, Height = 18, Margin = new Thickness(1.5), BorderBrush = (Brush)FindResource("Steel"), BorderThickness = new Thickness(1), Background = Brushes.White, Cursor = Cursors.Hand };
                b.MouseEnter += (_, _) =>
                {
                    for (var i = 0; i < rows; i++)
                        for (var j = 0; j < cols; j++)
                            cells[i, j].Background = i <= rr && j <= cc ? (Brush)FindResource("AccentSoft") : Brushes.White;
                    label.Text = $"{cc + 1} Spalten × {rr + 1} Zeilen";
                };
                b.MouseLeftButtonUp += (_, _) => { popup.IsOpen = false; InsertTable(rr + 1, cc + 1); };
                cells[r, c] = b;
                grid.Children.Add(b);
            }
        var panel = new StackPanel();
        panel.Children.Add(label);
        panel.Children.Add(grid);
        popup.Child = new Border
        {
            Background = Brushes.White, BorderBrush = (Brush)FindResource("Line"), BorderThickness = new Thickness(1), CornerRadius = new CornerRadius(8), Padding = new Thickness(10),
            Child = panel, Effect = new System.Windows.Media.Effects.DropShadowEffect { BlurRadius = 14, ShadowDepth = 3, Opacity = 0.18 }
        };
        popup.IsOpen = true;
    }

    void InsertTable(int rows, int cols)
    {
        var width = (_page.Width - _page.Left - _page.Right - 2) / cols;
        var table = NewTable(rows, cols, width);
        Editor.BeginChange();
        try
        {
            var p = Editor.CaretPosition.Paragraph;
            if (p == null)
            {
                Editor.Document.Blocks.Add(table);
            }
            else if (new TextRange(p.ContentStart, p.ContentEnd).Text.Length == 0 && p.Parent is FlowDocument or TableCell or Section)
            {
                p.SiblingBlocks!.InsertBefore(p, table); // leerer Absatz: Tabelle davor, Absatz bleibt zum Weiterschreiben
            }
            else
            {
                p.SiblingBlocks!.InsertAfter(p, table);
                if (table.NextBlock == null) table.SiblingBlocks!.InsertAfter(table, new Paragraph { Margin = new Thickness(0, 0, 0, ParaAfter) });
            }
            var first = table.RowGroups[0].Rows[0].Cells[0].Blocks.FirstBlock;
            Editor.CaretPosition = first.ContentStart.GetInsertionPosition(LogicalDirection.Forward);
        }
        finally { Editor.EndChange(); }
        Editor.Focus();
    }

    static Table NewTable(int rows, int cols, double colWidth)
    {
        var table = new Table { CellSpacing = 0, BorderBrush = Brushes.Black, BorderThickness = new Thickness(0.75, 0.75, 0, 0), Margin = new Thickness(0, 0, 0, ParaAfter) };
        for (var c = 0; c < cols; c++) table.Columns.Add(new TableColumn { Width = new GridLength(colWidth) });
        var group = new TableRowGroup();
        for (var r = 0; r < rows; r++) group.Rows.Add(NewRow(cols));
        table.RowGroups.Add(group);
        return table;
    }

    static TableRow NewRow(int cols)
    {
        var row = new TableRow();
        for (var c = 0; c < cols; c++) row.Cells.Add(NewCell());
        return row;
    }

    static TableCell NewCell() => new(new Paragraph { Margin = new Thickness(0) })
    {
        BorderBrush = Brushes.Black, BorderThickness = new Thickness(0, 0, 0.75, 0.75), Padding = new Thickness(5, 2, 5, 2)
    };

    void PageBreak_Click(object sender, RoutedEventArgs e)
    {
        Editor.BeginChange();
        try
        {
            var p = Editor.CaretPosition.Paragraph;
            // Am Absatzanfang: dieser Absatz beginnt auf einer neuen Seite – sonst Absatz teilen
            if (p == null || Editor.CaretPosition.CompareTo(p.ContentStart.GetInsertionPosition(LogicalDirection.Forward)) != 0)
            {
                EditingCommands.EnterParagraphBreak.Execute(null, Editor);
                p = Editor.CaretPosition.Paragraph;
            }
            if (p != null)
            {
                p.BreakPageBefore = true;
                p.BorderBrush = BreakBrush;
                p.BorderThickness = new Thickness(0, 1, 0, 0);
                p.Padding = new Thickness(0, 8, 0, 0);
            }
        }
        finally { Editor.EndChange(); }
        Editor.Focus();
    }

    void Date_Click(object sender, RoutedEventArgs e)
    {
        Editor.BeginChange();
        Editor.Selection.Text = DateTime.Today.ToString("d. MMMM yyyy", De);
        Editor.CaretPosition = Editor.Selection.End;
        Editor.EndChange();
        Editor.Focus();
    }

    // ================================================================ Kontextmenü

    void Editor_ContextMenuOpening(object sender, ContextMenuEventArgs e)
    {
        var menu = Editor.ContextMenu!;
        menu.Items.Clear();

        // Rechtschreibung
        var err = Editor.GetSpellingError(Editor.CaretPosition);
        if (err != null)
        {
            var any = false;
            foreach (var s in err.Suggestions.Take(6))
            {
                var mi = new MenuItem { Header = s, FontWeight = FontWeights.SemiBold, Command = EditingCommands.CorrectSpellingError, CommandParameter = s, CommandTarget = Editor };
                menu.Items.Add(mi);
                any = true;
            }
            if (!any) menu.Items.Add(new MenuItem { Header = "(keine Vorschläge)", IsEnabled = false });
            menu.Items.Add(new MenuItem { Header = "Ignorieren", Command = EditingCommands.IgnoreSpellingError, CommandTarget = Editor });
            menu.Items.Add(new Separator());
        }

        menu.Items.Add(new MenuItem { Header = "Ausschneiden", Command = ApplicationCommands.Cut, CommandTarget = Editor, InputGestureText = "Strg+X" });
        menu.Items.Add(new MenuItem { Header = "Kopieren", Command = ApplicationCommands.Copy, CommandTarget = Editor, InputGestureText = "Strg+C" });
        menu.Items.Add(new MenuItem { Header = "Einfügen", Command = ApplicationCommands.Paste, CommandTarget = Editor, InputGestureText = "Strg+V" });

        var img = SelectedImage();
        if (img != null)
        {
            menu.Items.Add(new Separator());
            AddItem(menu, "Bild größer", () => ResizeImage(img, 1.2));
            AddItem(menu, "Bild kleiner", () => ResizeImage(img, 1 / 1.2));
            AddItem(menu, "Bild auf Seitenbreite", () => ResizeImage(img, (_page.Width - _page.Left - _page.Right - 2) / img.Width));
        }

        var cell = FindAncestor<TableCell>(Editor.CaretPosition.Parent);
        if (cell != null)
        {
            menu.Items.Add(new Separator());
            AddItem(menu, "Zeile darunter einfügen", () => TableRowInsert(cell, true));
            AddItem(menu, "Zeile darüber einfügen", () => TableRowInsert(cell, false));
            AddItem(menu, "Spalte rechts einfügen", () => TableColInsert(cell));
            AddItem(menu, "Zeile löschen", () => TableRowDelete(cell));
            AddItem(menu, "Spalte löschen", () => TableColDelete(cell));
            AddItem(menu, "Tabelle löschen", () => TableDelete(cell));
        }

        var para = Editor.CaretPosition.Paragraph;
        if (para?.BreakPageBefore == true)
        {
            menu.Items.Add(new Separator());
            AddItem(menu, "Seitenumbruch entfernen", () =>
            {
                Editor.BeginChange();
                para.BreakPageBefore = false;
                para.ClearValue(Block.BorderBrushProperty);
                para.ClearValue(Block.BorderThicknessProperty);
                para.ClearValue(Block.PaddingProperty);
                Editor.EndChange();
            });
        }
    }

    static void AddItem(ContextMenu menu, string text, Action a)
    {
        var mi = new MenuItem { Header = text };
        mi.Click += (_, _) => a();
        menu.Items.Add(mi);
    }

    static T? FindAncestor<T>(DependencyObject? d) where T : class
    {
        while (d != null)
        {
            if (d is T t) return t;
            d = d is FrameworkContentElement fce ? fce.Parent : d is FrameworkElement fe ? fe.Parent : null;
        }
        return null;
    }

    Image? SelectedImage()
    {
        var sel = Editor.Selection;
        for (var p = sel.Start; p != null && p.CompareTo(sel.End) <= 0; p = p.GetNextContextPosition(LogicalDirection.Forward))
        {
            if (p.GetAdjacentElement(LogicalDirection.Forward) is InlineUIContainer { Child: Image i }) return i;
            if (p.CompareTo(sel.End) == 0) break;
        }
        if (Editor.CaretPosition.GetAdjacentElement(LogicalDirection.Backward) is InlineUIContainer { Child: Image j }) return j;
        if (Editor.CaretPosition.GetAdjacentElement(LogicalDirection.Forward) is InlineUIContainer { Child: Image k }) return k;
        return null;
    }

    void ResizeImage(Image img, double k)
    {
        Editor.BeginChange();
        img.Width = Math.Max(16, img.Width * k);
        img.Height = Math.Max(16, img.Height * k);
        Editor.EndChange();
        _dirty = true;
        UpdateTitle();
    }

    void TableRowInsert(TableCell cell, bool below)
    {
        if (cell.Parent is not TableRow row || row.Parent is not TableRowGroup group) return;
        Editor.BeginChange();
        var cols = row.Cells.Sum(c => Math.Max(1, c.ColumnSpan));
        var nr = NewRow(cols);
        var idx = group.Rows.IndexOf(row);
        group.Rows.Insert(below ? idx + 1 : idx, nr);
        Editor.CaretPosition = nr.Cells[0].ContentStart.GetInsertionPosition(LogicalDirection.Forward);
        Editor.EndChange();
        Editor.Focus();
    }

    void TableRowDelete(TableCell cell)
    {
        if (cell.Parent is not TableRow row || row.Parent is not TableRowGroup group) return;
        if (group.Rows.Count <= 1) { TableDelete(cell); return; }
        Editor.BeginChange();
        group.Rows.Remove(row);
        Editor.EndChange();
        _dirty = true; UpdateTitle();
    }

    void TableColInsert(TableCell cell)
    {
        if (cell.Parent is not TableRow row || row.Parent is not TableRowGroup group || group.Parent is not Table table) return;
        var idx = row.Cells.IndexOf(cell);
        Editor.BeginChange();
        var colCount = Math.Max(1, table.Columns.Count) + 1;
        var width = (_page.Width - _page.Left - _page.Right - 2) / colCount;
        table.Columns.Insert(Math.Min(idx + 1, table.Columns.Count), new TableColumn());
        foreach (var c in table.Columns) c.Width = new GridLength(width);
        foreach (var g in table.RowGroups)
            foreach (var r in g.Rows)
                r.Cells.Insert(Math.Min(idx + 1, r.Cells.Count), NewCell());
        Editor.EndChange();
        _dirty = true; UpdateTitle();
    }

    void TableColDelete(TableCell cell)
    {
        if (cell.Parent is not TableRow row || row.Parent is not TableRowGroup group || group.Parent is not Table table) return;
        var idx = row.Cells.IndexOf(cell);
        if (row.Cells.Count <= 1) { TableDelete(cell); return; }
        Editor.BeginChange();
        foreach (var g in table.RowGroups)
            foreach (var r in g.Rows)
                if (idx < r.Cells.Count) r.Cells.RemoveAt(idx);
        if (idx < table.Columns.Count) table.Columns.RemoveAt(idx);
        Editor.EndChange();
        _dirty = true; UpdateTitle();
    }

    void TableDelete(TableCell cell)
    {
        var table = FindAncestor<Table>(cell);
        if (table?.SiblingBlocks == null) return;
        Editor.BeginChange();
        var after = table.NextBlock;
        table.SiblingBlocks.Remove(table);
        if (Editor.Document.Blocks.Count == 0) Editor.Document.Blocks.Add(new Paragraph());
        Editor.EndChange();
        _dirty = true; UpdateTitle();
    }

    // ================================================================ Suchen & Ersetzen

    void Find_Click(object sender, RoutedEventArgs e)
    {
        FindPanel.Visibility = Visibility.Visible;
        if (!Editor.Selection.IsEmpty && !Editor.Selection.Text.Contains('\n')) FindBox.Text = Editor.Selection.Text;
        FindBox.Focus();
        FindBox.SelectAll();
    }

    void FindClose_Click(object sender, RoutedEventArgs e)
    {
        FindPanel.Visibility = Visibility.Collapsed;
        Editor.Focus();
    }

    void FindBox_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter) { FindNext_Click(sender, e); e.Handled = true; }
    }

    void FindNext_Click(object sender, RoutedEventArgs e)
    {
        if (!FindNext(Editor.Selection.End, wrap: true)) Ui.Info(this, $"„{FindBox.Text}“ wurde nicht gefunden.");
    }

    bool FindNext(TextPointer from, bool wrap)
    {
        var q = FindBox.Text;
        if (q.Length == 0) return false;
        var range = Find(from, Editor.Document.ContentEnd, q) ?? (wrap ? Find(Editor.Document.ContentStart, from, q) : null);
        if (range == null) return false;
        Editor.Selection.Select(range.Start, range.End);
        Editor.Focus();
        // sichtbar machen
        var rect = range.Start.GetCharacterRect(LogicalDirection.Forward);
        if (!rect.IsEmpty) Editor.CaretPosition.Paragraph?.BringIntoView();
        return true;
    }

    static TextRange? Find(TextPointer start, TextPointer end, string q)
    {
        for (var p = start; p != null && p.CompareTo(end) < 0; p = p.GetNextContextPosition(LogicalDirection.Forward))
        {
            if (p.GetPointerContext(LogicalDirection.Forward) != TextPointerContext.Text) continue;
            var text = p.GetTextInRun(LogicalDirection.Forward);
            var i = text.IndexOf(q, StringComparison.CurrentCultureIgnoreCase);
            if (i < 0) continue;
            var s = p.GetPositionAtOffset(i);
            var en = s?.GetPositionAtOffset(q.Length);
            if (s == null || en == null || en.CompareTo(end) > 0) continue;
            return new TextRange(s, en);
        }
        return null;
    }

    void Replace_Click(object sender, RoutedEventArgs e)
    {
        if (string.Equals(Editor.Selection.Text, FindBox.Text, StringComparison.CurrentCultureIgnoreCase) && FindBox.Text.Length > 0)
        {
            Editor.Selection.Text = ReplaceBox.Text;
            Editor.CaretPosition = Editor.Selection.End;
        }
        FindNext(Editor.Selection.End, wrap: true);
    }

    void ReplaceAll_Click(object sender, RoutedEventArgs e)
    {
        var q = FindBox.Text;
        if (q.Length == 0) return;
        var n = 0;
        Editor.BeginChange();
        try
        {
            var pos = Editor.Document.ContentStart;
            while (Find(pos, Editor.Document.ContentEnd, q) is { } r)
            {
                r.Text = ReplaceBox.Text;
                pos = r.End;
                n++;
                if (n > 100000) break;
            }
        }
        finally { Editor.EndChange(); }
        Ui.Info(this, n == 0 ? $"„{q}“ wurde nicht gefunden." : $"{n}-mal ersetzt.");
    }

    // ================================================================ Hinweisleiste

    void ShowInfo(string text) { InfoText.Text = text; InfoBar.Visibility = Visibility.Visible; }
    void HideInfo() => InfoBar.Visibility = Visibility.Collapsed;
    void InfoClose_Click(object sender, RoutedEventArgs e) => HideInfo();
}
