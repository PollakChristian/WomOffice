using System.Globalization;
using System.Windows;
using System.Windows.Markup;
using System.Windows.Threading;
using WomOffice.Tabelle;
using WomOffice.Text;

namespace WomOffice;

public partial class App : Application
{
    /// <summary>true = WomCalc, false = WomText (entscheidet sich beim Start und bleibt für den Prozess gleich).</summary>
    public static bool IsTabelle { get; private set; }

    public static string AppName => IsTabelle ? "WomCalc" : "WomText";

    static readonly string[] TabelleEndungen = { ".xlsx", ".xlsm", ".csv", ".xls", ".ods" };

    protected override void OnStartup(StartupEventArgs e)
    {
        base.OnStartup(e);

        // Deutsch überall: Zahlen (1.234,56), Datumsangaben, Rechtschreibprüfung
        var de = new CultureInfo("de-DE");
        CultureInfo.DefaultThreadCurrentCulture = de;
        CultureInfo.DefaultThreadCurrentUICulture = de;
        Thread.CurrentThread.CurrentCulture = de;
        Thread.CurrentThread.CurrentUICulture = de;
        FrameworkElement.LanguageProperty.OverrideMetadata(typeof(FrameworkElement),
            new FrameworkPropertyMetadata(XmlLanguage.GetLanguage("de-DE")));
        FrameworkContentElement.LanguageProperty.OverrideMetadata(typeof(System.Windows.Documents.TextElement),
            new FrameworkPropertyMetadata(XmlLanguage.GetLanguage("de-DE")));

        DispatcherUnhandledException += OnError;

        var args = e.Args.ToList();
        var st = args.FindIndex(a => a.Equals("/selbsttest", StringComparison.OrdinalIgnoreCase));
        if (st >= 0)
        {
            var code = SelfTest.Run(st + 1 < args.Count ? args[st + 1] : Path.Combine(Path.GetTempPath(), "WomOffice-Selbsttest"));
            Shutdown(code);
            return;
        }
        var file = args.FirstOrDefault(a => !a.StartsWith('/'));
        var exe = Path.GetFileNameWithoutExtension(Environment.ProcessPath ?? "") ?? "";

        if (args.Any(a => a.Equals("/calc", StringComparison.OrdinalIgnoreCase) || a.Equals("/tabelle", StringComparison.OrdinalIgnoreCase))) IsTabelle = true;
        else if (args.Any(a => a.Equals("/text", StringComparison.OrdinalIgnoreCase))) IsTabelle = false;
        else if (exe.Contains("Calc", StringComparison.OrdinalIgnoreCase) || exe.Contains("Tabelle", StringComparison.OrdinalIgnoreCase)) IsTabelle = true;
        else if (exe.Contains("Text", StringComparison.OrdinalIgnoreCase)) IsTabelle = false;
        else if (file != null) IsTabelle = TabelleEndungen.Contains(Path.GetExtension(file).ToLowerInvariant());

        Window w = IsTabelle ? new TabelleWindow(file) : new TextWindow(file);
        w.Show();
        _ = Aktualisierung.BeimStartAsync(w);
    }

    static void OnError(object sender, DispatcherUnhandledExceptionEventArgs e)
    {
        e.Handled = true;
        try
        {
            File.AppendAllText(Path.Combine(Settings.Dir, "fehler.log"), $"{DateTime.Now:yyyy-MM-dd HH:mm:ss}  {e.Exception}\n\n");
        }
        catch { }
        MessageBox.Show("Da ist etwas schiefgegangen:\n\n" + e.Exception.Message + "\n\nIhr Dokument ist noch geöffnet – speichern Sie es am besten jetzt.",
            AppName, MessageBoxButton.OK, MessageBoxImage.Warning);
    }
}
