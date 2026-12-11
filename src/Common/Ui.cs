using System.Printing;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Diagnostics;

namespace WomOffice;

public static class Ui
{
    public static ImageSource AppIcon(bool tabelle) =>
        BitmapFrame.Create(new Uri($"pack://application:,,,/Assets/{(tabelle ? "tabelle" : "text")}.ico"));

    /// <summary>
    /// Passt das Fenster an den Bildschirm an (Titelleiste immer sichtbar) und startet es maximiert.
    /// Beim Verkleinern hat es dann eine Größe, die auf den Bildschirm passt.
    /// </summary>
    public static void FitToScreen(Window w, bool maximize)
    {
        var wa = SystemParameters.WorkArea;
        w.WindowStartupLocation = WindowStartupLocation.Manual;
        w.MinWidth = Math.Min(w.MinWidth, wa.Width);
        w.MinHeight = Math.Min(w.MinHeight, wa.Height);
        w.Width = Math.Max(w.MinWidth, Math.Min(w.Width, wa.Width - 40));
        w.Height = Math.Max(w.MinHeight, Math.Min(w.Height, wa.Height - 40));
        w.Left = wa.Left + Math.Max(0, (wa.Width - w.Width) / 2);
        w.Top = wa.Top + Math.Max(0, (wa.Height - w.Height) / 2);
        if (maximize) w.WindowState = WindowState.Maximized;
    }

    public static void Info(Window owner, string text) =>
        MessageBox.Show(owner, text, App.AppName, MessageBoxButton.OK, MessageBoxImage.Information);

    public static void Error(Window owner, string text) =>
        MessageBox.Show(owner, text, App.AppName, MessageBoxButton.OK, MessageBoxImage.Warning);

    public static bool Confirm(Window owner, string text) =>
        MessageBox.Show(owner, text, App.AppName, MessageBoxButton.YesNo, MessageBoxImage.Question) == MessageBoxResult.Yes;

    /// <summary>Ja = speichern, Nein = verwerfen, Abbrechen = zurück</summary>
    public static MessageBoxResult AskSave(Window owner, string docName) =>
        MessageBox.Show(owner, $"Möchten Sie die Änderungen an „{docName}“ speichern?", App.AppName,
            MessageBoxButton.YesNoCancel, MessageBoxImage.Question);

    public static void OpenWithShell(string file)
    {
        try { Process.Start(new ProcessStartInfo(file) { UseShellExecute = true }); } catch { }
    }

    /// <summary>Kleines Eingabefenster im WomOffice-Stil.</summary>
    public static string? Input(Window owner, string title, string prompt, string value = "")
    {
        var w = new Window
        {
            Title = title, Owner = owner, SizeToContent = SizeToContent.WidthAndHeight, ResizeMode = ResizeMode.NoResize,
            WindowStartupLocation = WindowStartupLocation.CenterOwner, ShowInTaskbar = false,
            Background = (Brush)Application.Current.Resources["Card"]
        };
        var box = new TextBox { Text = value, Width = 320, Margin = new Thickness(0, 8, 0, 16) };
        var ok = new Button { Content = "OK", Style = (Style)Application.Current.Resources["Primary"], IsDefault = true, MinWidth = 90 };
        var cancel = new Button { Content = "Abbrechen", Style = (Style)Application.Current.Resources["Outline"], IsCancel = true, MinWidth = 90, Margin = new Thickness(0, 0, 8, 0) };
        ok.Click += (_, _) => w.DialogResult = true;
        var buttons = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right };
        buttons.Children.Add(cancel);
        buttons.Children.Add(ok);
        var panel = new StackPanel { Margin = new Thickness(22) };
        panel.Children.Add(new TextBlock { Text = prompt, Foreground = (Brush)Application.Current.Resources["Ink"], FontSize = 13 });
        panel.Children.Add(box);
        panel.Children.Add(buttons);
        w.Content = panel;
        w.Loaded += (_, _) => { box.Focus(); box.SelectAll(); };
        return w.ShowDialog() == true ? box.Text : null;
    }

    /// <summary>Farbauswahl als Aufklappfeld unter einem Knopf. null = „Automatisch/Keine“.</summary>
    public static void PickColor(FrameworkElement anchor, string noneText, Action<Color?> chosen)
    {
        string[] colors =
        {
            "#000000", "#404040", "#7F7F7F", "#BFBFBF", "#FFFFFF", "#0E2546", "#1F4E79", "#2E75B6",
            "#C00000", "#FF0000", "#FFC000", "#FFFF00", "#92D050", "#00B050", "#00B0F0", "#7030A0",
            "#F4CCCC", "#FCE4D6", "#FFF2CC", "#E2EFDA", "#DDEBF7", "#E3F6F9", "#EADCF4", "#EDEDED"
        };
        var popup = new Popup { PlacementTarget = anchor, Placement = PlacementMode.Bottom, StaysOpen = false, AllowsTransparency = true };
        var wrap = new WrapPanel { Width = 8 * 26 };
        foreach (var c in colors)
        {
            var col = (Color)ColorConverter.ConvertFromString(c);
            var b = new Button
            {
                Width = 22, Height = 22, Margin = new Thickness(2), Cursor = Cursors.Hand, ToolTip = c,
                Template = SwatchTemplate(), Background = new SolidColorBrush(col)
            };
            b.Click += (_, _) => { popup.IsOpen = false; chosen(col); };
            wrap.Children.Add(b);
        }
        var none = new Button { Content = noneText, Style = (Style)Application.Current.Resources["Ghost"], Margin = new Thickness(0, 6, 0, 0), HorizontalAlignment = HorizontalAlignment.Stretch };
        none.Click += (_, _) => { popup.IsOpen = false; chosen(null); };
        var stack = new StackPanel();
        stack.Children.Add(wrap);
        stack.Children.Add(none);
        popup.Child = new Border
        {
            Background = Brushes.White, BorderBrush = (Brush)Application.Current.Resources["Line"], BorderThickness = new Thickness(1),
            CornerRadius = new CornerRadius(8), Padding = new Thickness(8), Child = stack,
            Effect = new System.Windows.Media.Effects.DropShadowEffect { BlurRadius = 14, ShadowDepth = 3, Opacity = 0.18 }
        };
        popup.IsOpen = true;
    }

    static ControlTemplate SwatchTemplate()
    {
        var t = new ControlTemplate(typeof(Button));
        var bd = new FrameworkElementFactory(typeof(Border));
        bd.SetValue(Border.CornerRadiusProperty, new CornerRadius(4));
        bd.SetValue(Border.BorderThicknessProperty, new Thickness(1));
        bd.SetValue(Border.BorderBrushProperty, new SolidColorBrush(Color.FromRgb(0xC9, 0xD1, 0xDC)));
        bd.SetBinding(Border.BackgroundProperty, new System.Windows.Data.Binding("Background") { RelativeSource = System.Windows.Data.RelativeSource.TemplatedParent });
        t.VisualTree = bd;
        return t;
    }

    /// <summary>„Zuletzt verwendet“-Menü an einen Knopf hängen.</summary>
    public static void ShowRecent(Button anchor, Action<string> open)
    {
        var menu = new ContextMenu { PlacementTarget = anchor, Placement = PlacementMode.Bottom };
        var list = Settings.Current.Zuletzt.Where(File.Exists).ToList();
        if (list.Count == 0) menu.Items.Add(new MenuItem { Header = "Noch keine Dateien geöffnet", IsEnabled = false });
        foreach (var f in list)
        {
            var mi = new MenuItem { Header = Path.GetFileName(f), ToolTip = f };
            mi.Click += (_, _) => open(f);
            menu.Items.Add(mi);
        }
        menu.Items.Add(new Separator());
        var upd = new MenuItem { Header = $"Nach Updates suchen (installiert: {Aktualisierung.AktuellText})" };
        upd.Click += async (_, _) => await Aktualisierung.SuchenAsync(Window.GetWindow(anchor));
        menu.Items.Add(upd);
        var auto = new MenuItem { Header = "Automatisch nach Updates suchen", IsCheckable = true, IsChecked = Aktualisierung.Zustand.Laden().Automatisch };
        auto.Click += (_, _) => { var z = Aktualisierung.Zustand.Laden(); z.Automatisch = auto.IsChecked; z.Speichern(); };
        menu.Items.Add(auto);
        menu.IsOpen = true;
    }
}

public static class PrintHelper
{
    /// <summary>Der in Windows eingebaute PDF-Drucker („Microsoft Print to PDF“).</summary>
    public static PrintQueue? PdfQueue()
    {
        try
        {
            using var server = new LocalPrintServer();
            return server.GetPrintQueues(new[] { EnumeratedPrintQueueTypes.Local, EnumeratedPrintQueueTypes.Connections })
                .FirstOrDefault(q => q.Name.Contains("Microsoft Print to PDF", StringComparison.OrdinalIgnoreCase))
                ?? server.GetPrintQueues().FirstOrDefault(q => q.Name.Contains("PDF", StringComparison.OrdinalIgnoreCase));
        }
        catch { return null; }
    }

    /// <summary>Druckt ein FlowDocument. pdf = direkt auf den PDF-Drucker (Windows fragt dann nach dem Dateinamen).</summary>
    public static void Print(Window owner, FlowDocument doc, string title, bool pdf, bool landscape = false)
    {
        var dlg = new PrintDialog();
        if (pdf)
        {
            var q = PdfQueue();
            if (q == null)
            {
                Ui.Error(owner, "Der PDF-Drucker von Windows („Microsoft Print to PDF“) wurde nicht gefunden.\n\nBitte wählen Sie im nächsten Fenster einen PDF-Drucker aus.");
                if (dlg.ShowDialog() != true) return;
            }
            else dlg.PrintQueue = q;
        }
        else if (dlg.ShowDialog() != true) return;

        try
        {
            if (landscape)
            {
                var ticket = dlg.PrintTicket ?? new PrintTicket();
                ticket.PageOrientation = PageOrientation.Landscape;
                dlg.PrintTicket = ticket;
            }
        }
        catch { }

        var paginator = ((IDocumentPaginatorSource)doc).DocumentPaginator;
        paginator.PageSize = new Size(doc.PageWidth, doc.PageHeight);
        dlg.PrintDocument(paginator, title);
    }
}

/// <summary>Einheiten: WPF rechnet in 1/96 Zoll.</summary>
public static class Units
{
    public const double Mm = 96 / 25.4;
    public static double PtToDip(double pt) => pt * 96 / 72;
    public static double DipToPt(double dip) => dip * 72 / 96;
    public static double TwipToDip(double tw) => tw / 15.0;
    public static int DipToTwip(double dip) => (int)Math.Round(dip * 15);
    public const double A4W = 210 * Mm, A4H = 297 * Mm;
}
