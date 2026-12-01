using System.Text.Json;

namespace WomOffice;

/// <summary>Absender für Briefe</summary>
public class Absender
{
    public string Name { get; set; } = "";
    public string Strasse { get; set; } = "";
    public string Ort { get; set; } = "";       // "12345 Musterstadt"
    public string Telefon { get; set; } = "";
    public string Email { get; set; } = "";
}

/// <summary>Kleine Einstellungsdatei: %APPDATA%\WomOffice\einstellungen.json</summary>
public class Settings
{
    public Absender Absender { get; set; } = new();
    public string Grussformel { get; set; } = "Mit freundlichen Grüßen";
    public List<string> ZuletztText { get; set; } = new();
    public List<string> ZuletztTabelle { get; set; } = new();
    public double ZoomText { get; set; } = 1.0;
    public double ZoomTabelle { get; set; } = 1.0;

    public static string Dir
    {
        get
        {
            var d = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "WomOffice");
            Directory.CreateDirectory(d);
            return d;
        }
    }

    static string FilePath => Path.Combine(Dir, "einstellungen.json");
    static Settings? _current;
    public static Settings Current => _current ??= Load();

    static Settings Load()
    {
        try
        {
            if (File.Exists(FilePath))
                return JsonSerializer.Deserialize<Settings>(File.ReadAllText(FilePath)) ?? new Settings();
        }
        catch { }
        return new Settings();
    }

    public void Save()
    {
        try
        {
            // Erst frisch einlesen, damit zwei offene Fenster sich nicht gegenseitig überschreiben
            var tmp = FilePath + ".tmp";
            File.WriteAllText(tmp, JsonSerializer.Serialize(this, new JsonSerializerOptions { WriteIndented = true }));
            File.Move(tmp, FilePath, true);
        }
        catch { }
    }

    public List<string> Zuletzt => App.IsTabelle ? ZuletztTabelle : ZuletztText;

    public void AddRecent(string file)
    {
        var fresh = Load();               // Liste aus anderen Fenstern übernehmen
        ZuletztText = fresh.ZuletztText;
        ZuletztTabelle = fresh.ZuletztTabelle;
        var list = Zuletzt;
        list.RemoveAll(f => string.Equals(f, file, StringComparison.OrdinalIgnoreCase));
        list.Insert(0, file);
        if (list.Count > 12) list.RemoveRange(12, list.Count - 12);
        Save();
    }
}
