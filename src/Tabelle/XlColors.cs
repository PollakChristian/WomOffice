using System.Windows.Media;
using ClosedXML.Excel;

namespace WomOffice.Tabelle;

/// <summary>Umrechnung der Excel-Farben (auch Designfarben mit Aufhellung) in WPF-Farben.</summary>
public static class XlColors
{
    // Standard-Office-Design
    static readonly Dictionary<XLThemeColor, Color> Theme = new()
    {
        [XLThemeColor.Background1] = Colors.White,
        [XLThemeColor.Text1] = Colors.Black,
        [XLThemeColor.Background2] = Color.FromRgb(0xE7, 0xE6, 0xE6),
        [XLThemeColor.Text2] = Color.FromRgb(0x44, 0x54, 0x6A),
        [XLThemeColor.Accent1] = Color.FromRgb(0x44, 0x72, 0xC4),
        [XLThemeColor.Accent2] = Color.FromRgb(0xED, 0x7D, 0x31),
        [XLThemeColor.Accent3] = Color.FromRgb(0xA5, 0xA5, 0xA5),
        [XLThemeColor.Accent4] = Color.FromRgb(0xFF, 0xC0, 0x00),
        [XLThemeColor.Accent5] = Color.FromRgb(0x5B, 0x9B, 0xD5),
        [XLThemeColor.Accent6] = Color.FromRgb(0x70, 0xAD, 0x47),
        [XLThemeColor.Hyperlink] = Color.FromRgb(0x05, 0x63, 0xC1),
        [XLThemeColor.FollowedHyperlink] = Color.FromRgb(0x95, 0x4F, 0x72),
    };

    static readonly Dictionary<XLColor, Color> Cache = new();

    public static Color ToWpf(XLColor? x, Color fallback)
    {
        if (x == null) return fallback;
        try
        {
            if (!x.HasValue) return fallback;
            if (Cache.TryGetValue(x, out var cached)) return cached;
            Color c;
            if (x.ColorType == XLColorType.Theme)
            {
                c = Theme.TryGetValue(x.ThemeColor, out var t) ? t : fallback;
                c = Tint(c, x.ThemeTint);
            }
            else if (x.ColorType == XLColorType.Indexed && x.Indexed == 64)
                return fallback; // „automatisch“
            else
            {
                var d = x.Color;
                c = Color.FromArgb(d.A == 0 ? (byte)255 : d.A, d.R, d.G, d.B);
            }
            Cache[x] = c;
            return c;
        }
        catch { return fallback; }
    }

    static Color Tint(Color c, double tint)
    {
        if (Math.Abs(tint) < 0.001) return c;
        byte f(byte v) => (byte)Math.Clamp(tint < 0 ? v * (1 + tint) : v + (255 - v) * tint, 0, 255);
        return Color.FromRgb(f(c.R), f(c.G), f(c.B));
    }

    public static XLColor FromWpf(Color c) => XLColor.FromArgb(c.R, c.G, c.B);
}
