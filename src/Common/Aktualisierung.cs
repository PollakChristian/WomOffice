using System.Diagnostics;
using System.Net.Http;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

namespace WomOffice;

/// <summary>
/// Automatische Updates über die Homepage (gleiches Verfahren wie in WomERP).
///
/// version.json + version.json.sig laden → Signatur mit dem eingebauten öffentlichen Schlüssel prüfen (nur mit dem
/// privaten Schlüssel des Herstellers erstellbar, siehe veroeffentlichen.sh) → ist die Version neuer, nachfragen →
/// passendes Setup (x64/arm64) laden → SHA-256 prüfen → Setup mit „/update /pid N /start Programm.exe“ starten und
/// dieses Programm beenden. Das Setup wartet, installiert still und startet das Programm wieder.
/// Automatisch wird höchstens einmal am Tag gesucht (auch wenn mehrere Fenster/Prozesse laufen).
/// </summary>
public static class Aktualisierung
{
    public const string Produkt = "WomOffice";
    public const string Adresse = "https://www.it-pollak.com/updates/womoffice/";

    // Gegenstück zu ~/.wom-update/privat.pem auf dem Entwickler-Mac (ECDSA P-256, für alle Wom-Programme gleich)
    const string OeffentlicherSchluessel = """
        -----BEGIN PUBLIC KEY-----
        MFkwEwYHKoZIzj0CAQYIKoZIzj0DAQcDQgAEF1RNF2dKBs8v6SEkWhLK8qmH/zdG
        vt3ozXdy/K17w+pfKN9fWcNKGJJBFMb5mrAFhkePbWUABidiMEo36QJyIg==
        -----END PUBLIC KEY-----
        """;

    public record Datei(string Name, string Sha256, long Groesse);
    public record UpdateInfo(string Version, string Datum, string Hinweise, Dictionary<string, Datei> Dateien);

    /// <summary>%APPDATA%\WomOffice\update.json – Einstellung und Zeitpunkt der letzten automatischen Suche.</summary>
    public class Zustand
    {
        public bool Automatisch { get; set; } = true;
        public DateTime ZuletztGeprueft { get; set; }

        static string Pfad => Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "WomOffice", "update.json");

        public static Zustand Laden()
        {
            try { if (File.Exists(Pfad)) return JsonSerializer.Deserialize<Zustand>(File.ReadAllText(Pfad)) ?? new(); }
            catch { }
            return new();
        }

        public void Speichern()
        {
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(Pfad)!);
                File.WriteAllText(Pfad, JsonSerializer.Serialize(this));
            }
            catch { }
        }
    }

    static readonly HttpClient Http = new() { Timeout = TimeSpan.FromMinutes(10) };
    static bool _laeuft;

    static Version Norm(Version v) => new(v.Major, v.Minor, Math.Max(0, v.Build));
    public static Version Aktuell => Norm(Assembly.GetExecutingAssembly().GetName().Version ?? new Version(0, 0));
    public static string AktuellText => Aktuell.ToString(3);
    static string Architektur => RuntimeInformation.ProcessArchitecture == Architecture.Arm64 ? "arm64" : "x64";
    static string DownloadOrdner => Path.Combine(Path.GetTempPath(), Produkt + "-Update");

    /// <summary>Prüft die Signatur und liefert die Update-Info, wenn eine neuere Version vorliegt, sonst null.</summary>
    public static async Task<UpdateInfo?> PruefenAsync()
    {
        var t = "?t=" + DateTime.UtcNow.Ticks; // Zwischenspeicher umgehen
        var json = await Http.GetByteArrayAsync(Adresse + "version.json" + t);
        var sig = Convert.FromBase64String((await Http.GetStringAsync(Adresse + "version.json.sig" + t)).Trim());

        using var ec = ECDsa.Create();
        ec.ImportFromPem(OeffentlicherSchluessel);
        if (!ec.VerifyData(json, sig, HashAlgorithmName.SHA256, DSASignatureFormat.Rfc3279DerSequence))
            throw new InvalidOperationException("Die Update-Information ist nicht korrekt signiert und wurde ignoriert.");

        var info = JsonSerializer.Deserialize<UpdateInfo>(json, new JsonSerializerOptions { PropertyNameCaseInsensitive = true })
                   ?? throw new InvalidOperationException("Die Update-Information ist leer.");
        if (!info.Dateien.ContainsKey(Architektur)) return null;
        return Norm(Version.Parse(info.Version)) > Aktuell ? info : null;
    }

    /// <summary>Beim Programmstart: höchstens einmal am Tag leise prüfen, nur bei neuer Version nachfragen.</summary>
    public static async Task BeimStartAsync(Window owner)
    {
        try { if (Directory.Exists(DownloadOrdner)) Directory.Delete(DownloadOrdner, true); } catch { }
        var z = Zustand.Laden();
        if (!z.Automatisch || (DateTime.Now - z.ZuletztGeprueft).TotalHours < 20) return;
        await Task.Delay(5000);
        if (_laeuft) return;
        UpdateInfo? info;
        try { info = await PruefenAsync(); }
        catch { return; } // offline, Homepage nicht erreichbar … → beim nächsten Start wieder
        z.ZuletztGeprueft = DateTime.Now;
        z.Speichern();
        if (info != null && owner.IsVisible) await AnbietenAsync(owner, info);
    }

    /// <summary>Menüpunkt/Knopf „Nach Updates suchen“: meldet auch „aktuell“ und Fehler.</summary>
    public static async Task SuchenAsync(Window? owner)
    {
        if (_laeuft) return;
        UpdateInfo? info;
        try { info = await PruefenAsync(); }
        catch (Exception ex)
        {
            Box(owner, "Die Suche nach Updates hat nicht geklappt:\n\n" + ex.Message + "\n\nBesteht eine Internetverbindung?", MessageBoxImage.Warning);
            return;
        }
        if (info == null) Box(owner, $"{Produkt} ist auf dem neuesten Stand (Version {AktuellText}).", MessageBoxImage.Information);
        else await AnbietenAsync(owner, info);
    }

    static MessageBoxResult Box(Window? owner, string text, MessageBoxImage icon, MessageBoxButton b = MessageBoxButton.OK) =>
        owner != null ? MessageBox.Show(owner, text, Produkt, b, icon) : MessageBox.Show(text, Produkt, b, icon);

    static async Task AnbietenAsync(Window? owner, UpdateInfo info)
    {
        var hinweise = string.IsNullOrWhiteSpace(info.Hinweise) ? "" : "\n\nNeu in dieser Version:\n" + info.Hinweise.Trim();
        if (Box(owner, $"Eine neue Version von {Produkt} ist verfügbar: {info.Version} (installiert: {AktuellText}).{hinweise}\n\n" +
                       $"Jetzt aktualisieren? {Produkt} wird dafür kurz geschlossen und danach automatisch wieder gestartet. " +
                       "Ihre Daten und Einstellungen bleiben erhalten.", MessageBoxImage.Question, MessageBoxButton.YesNo) != MessageBoxResult.Yes)
            return;
        await InstallierenAsync(owner, info);
    }

    static async Task InstallierenAsync(Window? owner, UpdateInfo info)
    {
        _laeuft = true;
        try
        {
            var datei = info.Dateien[Architektur];
            if (datei.Name.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0 || datei.Name.Contains(".."))
                throw new InvalidOperationException("Ungültiger Dateiname in der Update-Information.");
            Directory.CreateDirectory(DownloadOrdner);
            var ziel = Path.Combine(DownloadOrdner, datei.Name);

            using var abbruch = new CancellationTokenSource();
            var (fenster, balken, text) = Fortschritt(owner, info.Version, abbruch);
            fenster.Show();
            try
            {
                using (var antwort = await Http.GetAsync(Adresse + Uri.EscapeDataString(datei.Name), HttpCompletionOption.ResponseHeadersRead, abbruch.Token))
                {
                    antwort.EnsureSuccessStatusCode();
                    var gesamt = antwort.Content.Headers.ContentLength ?? datei.Groesse;
                    await using var quelle = await antwort.Content.ReadAsStreamAsync(abbruch.Token);
                    await using var dst = File.Create(ziel);
                    var puffer = new byte[1 << 16];
                    long geladen = 0;
                    int n;
                    while ((n = await quelle.ReadAsync(puffer, abbruch.Token)) > 0)
                    {
                        await dst.WriteAsync(puffer.AsMemory(0, n), abbruch.Token);
                        geladen += n;
                        if (gesamt > 0) balken.Value = geladen * 100.0 / gesamt;
                        text.Text = $"{geladen / 1048576.0:0.0} von {gesamt / 1048576.0:0.0} MB geladen …";
                    }
                }
                text.Text = "Download wird geprüft …";
                string hash;
                await using (var f = File.OpenRead(ziel))
                    hash = Convert.ToHexString(await SHA256.HashDataAsync(f, abbruch.Token));
                if (!hash.Equals(datei.Sha256, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("Die heruntergeladene Datei ist beschädigt oder wurde verändert (Prüfsumme stimmt nicht). Bitte später erneut versuchen.");
            }
            catch (OperationCanceledException) when (abbruch.IsCancellationRequested) { return; }
            finally { if (fenster.IsVisible) fenster.Close(); }

            // Alle Fenster schließen – dabei kann der Benutzer noch speichern oder abbrechen
            foreach (var w in Application.Current.Windows.Cast<Window>().ToList()) w.Close();
            if (Application.Current.Windows.Cast<Window>().Any(w => w.IsVisible))
            {
                Box(null, "Das Update wurde nicht installiert, weil noch ein Fenster geöffnet ist. Beim nächsten Start wird es erneut angeboten.", MessageBoxImage.Information);
                new Zustand { Automatisch = Zustand.Laden().Automatisch }.Speichern(); // nächster Start fragt wieder
                return;
            }

            var start = Path.GetFileName(Environment.ProcessPath ?? Produkt + ".exe");
            Process.Start(new ProcessStartInfo(ziel, $"/update /pid {Environment.ProcessId} /start \"{start}\"") { UseShellExecute = false });
            Application.Current.Shutdown();
        }
        catch (Exception ex)
        {
            Box(owner?.IsVisible == true ? owner : null, "Das Update konnte nicht geladen werden:\n\n" + ex.Message, MessageBoxImage.Warning);
        }
        finally { _laeuft = false; }
    }

    static (Window, ProgressBar, TextBlock) Fortschritt(Window? owner, string version, CancellationTokenSource abbruch)
    {
        var balken = new ProgressBar { Height = 8, Maximum = 100, Margin = new Thickness(0, 12, 0, 8) };
        var text = new TextBlock { Text = "Verbindung wird aufgebaut …", FontSize = 12, Foreground = Brushes.DimGray };
        var knopf = new Button { Content = "Abbrechen", Padding = new Thickness(16, 5, 16, 5), HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(0, 10, 0, 0) };
        knopf.Click += (_, _) => abbruch.Cancel();
        var sp = new StackPanel { Margin = new Thickness(24) };
        sp.Children.Add(new TextBlock { Text = $"{Produkt} {version} wird heruntergeladen", FontSize = 15, FontWeight = FontWeights.SemiBold });
        sp.Children.Add(balken);
        sp.Children.Add(text);
        sp.Children.Add(knopf);
        var w = new Window
        {
            Title = Produkt, Content = sp, Width = 440, SizeToContent = SizeToContent.Height, ResizeMode = ResizeMode.NoResize,
            FontFamily = new FontFamily("Segoe UI"), Background = Brushes.White, ShowInTaskbar = owner == null,
            WindowStartupLocation = owner != null ? WindowStartupLocation.CenterOwner : WindowStartupLocation.CenterScreen,
            Owner = owner
        };
        w.Closing += (_, _) => abbruch.Cancel();
        return (w, balken, text);
    }
}
