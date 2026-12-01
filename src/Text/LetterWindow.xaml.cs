using System.Windows;
using System.Windows.Controls;

namespace WomOffice.Text;

public partial class LetterWindow : Window
{
    public LetterData Data { get; private set; } = new();

    public LetterWindow()
    {
        InitializeComponent();
        MaxHeight = SystemParameters.WorkArea.Height;
        var s = Settings.Current;
        AName.Text = s.Absender.Name;
        AStrasse.Text = s.Absender.Strasse;
        AOrt.Text = s.Absender.Ort;
        ATelefon.Text = s.Absender.Telefon;
        AEmail.Text = s.Absender.Email;
        Ort.Text = CityOf(s.Absender.Ort);
        AOrt.TextChanged += (_, _) => { if (Ort.Text.Length == 0 || Ort.Text == CityOf(_lastOrt)) Ort.Text = CityOf(AOrt.Text); _lastOrt = AOrt.Text; };
        _lastOrt = AOrt.Text;
        Datum.SelectedDate = DateTime.Today;
        Anrede.SelectedIndex = 0;
        Gruss.Text = string.IsNullOrWhiteSpace(s.Grussformel) ? "Mit freundlichen Grüßen" : s.Grussformel;
        Loaded += (_, _) => (AName.Text.Length == 0 ? AName : Empfaenger).Focus();
    }

    string _lastOrt = "";

    /// <summary>„12345 Musterstadt“ → „Musterstadt“</summary>
    static string CityOf(string plzOrt)
    {
        var t = plzOrt.Trim();
        var i = t.IndexOf(' ');
        return i > 0 && t[..i].All(char.IsDigit) ? t[(i + 1)..].Trim() : t;
    }

    void Ok_Click(object sender, RoutedEventArgs e)
    {
        Data = new LetterData
        {
            Absender = new Absender { Name = AName.Text.Trim(), Strasse = AStrasse.Text.Trim(), Ort = AOrt.Text.Trim(), Telefon = ATelefon.Text.Trim(), Email = AEmail.Text.Trim() },
            Empfaenger = Empfaenger.Text,
            Ort = Ort.Text,
            Datum = Datum.SelectedDate ?? DateTime.Today,
            Betreff = Betreff.Text,
            Anrede = Anrede.Text,
            Gruss = Gruss.Text
        };
        if (Remember.IsChecked == true)
        {
            Settings.Current.Absender = Data.Absender;
            Settings.Current.Grussformel = Data.Gruss;
            Settings.Current.Save();
        }
        DialogResult = true;
    }
}
