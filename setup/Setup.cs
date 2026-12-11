using System;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Win32;

namespace WomOfficeSetup
{
    static class Program
    {
        [STAThread]
        static int Main(string[] args)
        {
            // Stille Installation/Deinstallation für Softwareverteilung (z. B. WomSetup):
            //   WomOffice-Setup.exe /quiet [/nodesktop] [/noassoc]      Deinstallieren.exe /quiet [/removedata]
            var quiet = Info.HasArg(args, "/quiet");
#if UNINSTALLER
            // Das Deinstallationsprogramm liegt im Programmordner und kann sich dort nicht selbst löschen:
            // daher eine Kopie im TEMP-Ordner starten.
            if (!Info.RelaunchFromTemp(args, out var dir, out var childExit)) return childExit;
            if (quiet)
            {
                try
                {
                    Info.CloseRunningAppQuiet();
                    SetupForm.Uninstall(dir, null, Info.HasArg(args, "/removedata"));
                    Info.Log("Deinstallation abgeschlossen: " + dir);
                    return 0;
                }
                catch (Exception ex) { Info.Log("FEHLER: " + ex); return 1; }
                finally { SetupForm.DeleteSelfLater(); }
            }
#else
            var dir = Info.InstalledDir() ?? Info.DefaultDir;
            if (Info.HasArg(args, "/update"))
            {
                // Automatisches Update aus WomOffice heraus:  WomOffice-Setup.exe /update /pid <Prozess-ID> /start <Programm.exe>
                // Wartet, bis das Programm beendet ist, installiert still und startet es wieder.
                var start = Info.ArgValue(args, "/start");
                if (string.IsNullOrEmpty(start) || start.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0 ||
                    !start.EndsWith(".exe", StringComparison.OrdinalIgnoreCase)) start = Info.TextExe;
                try
                {
                    if (!Info.WaitForApp(args)) return 1; // Benutzer hat abgebrochen – alte Version bleibt
                    SetupForm.Install(dir, null, File.Exists(Info.DesktopText) || File.Exists(Info.DesktopTabelle), false);
                    Info.Log("Update abgeschlossen: " + dir + " (Version " + Info.Version + ")");
                }
                catch (Exception ex)
                {
                    Info.Log("FEHLER beim Update: " + ex);
                    MessageBox.Show("Das Update von WomOffice konnte nicht installiert werden:\n\n" + ex.Message +
                                    "\n\nIhre Daten sind davon nicht betroffen. Bitte starten Sie den PC neu und versuchen Sie es noch einmal.",
                        "WomOffice-Update", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                var exe = Path.Combine(dir, start);
                try { if (File.Exists(exe)) Process.Start(new ProcessStartInfo(exe) { WorkingDirectory = dir, UseShellExecute = true }); } catch { }
                return 0;
            }
            if (quiet)
            {
                try
                {
                    Info.CloseRunningAppQuiet();
                    SetupForm.Install(dir, null, !Info.HasArg(args, "/nodesktop"), !Info.HasArg(args, "/noassoc"));
                    Info.Log("Installation abgeschlossen: " + dir + " (Version " + Info.Version + ")");
                    return 0;
                }
                catch (Exception ex) { Info.Log("FEHLER: " + ex); return 1; }
            }
#endif
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new SetupForm(dir));
            return 0;
        }
    }

    // ===================================================================== Pfade & Registrierung

    static class Info
    {
        public const string AppName = "WomOffice";
        public const string Publisher = "Christian Pollak";
        public const string PayloadExe = "WomOffice.exe";
        public const string TextExe = "WomText.exe";
        public const string TabelleExe = "WomCalc.exe";
        public static readonly string[] ProcessNames = { "WomText", "WomCalc", "WomTabelle", "WomOffice" };
        public const string UninstallExe = "Deinstallieren.exe";
        public const string GuideFile = "Anleitung.html";
        public const string RegKey = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\WomOffice";

        public static string Version => Assembly.GetExecutingAssembly().GetName().Version.ToString(3);

        public static string DefaultDir => Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Programs", "WomOffice");

        public static string DataDir => Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "WomOffice");

        static string Programs => Environment.GetFolderPath(Environment.SpecialFolder.Programs);
        static string Desktop => Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);

        public static string StartMenuText => Path.Combine(Programs, "WomText.lnk");
        public static string StartMenuTabelle => Path.Combine(Programs, "WomCalc.lnk");
        public static string StartMenuGuideLink => Path.Combine(Programs, "WomOffice – Anleitung.lnk");
        public static string DesktopText => Path.Combine(Desktop, "WomText.lnk");
        public static string DesktopTabelle => Path.Combine(Desktop, "WomCalc.lnk");

        static string Reg(string name)
        {
            try
            {
                using (var k = Registry.CurrentUser.OpenSubKey(RegKey))
                    return k?.GetValue(name) as string;
            }
            catch { return null; }
        }

        public static string InstalledVersion() => Reg("DisplayVersion");

        public static string InstalledDir()
        {
            var d = Reg("InstallLocation");
            return string.IsNullOrWhiteSpace(d) ? null : d.TrimEnd('\\');
        }

        /// <summary>Nur Ordner namens "WomOffice" werden komplett gelöscht – Schutz vor falschen Pfaden.</summary>
        public static bool IsSafeAppDir(string dir) =>
            !string.IsNullOrWhiteSpace(dir) &&
            string.Equals(Path.GetFileName(dir.TrimEnd('\\')), "WomOffice", StringComparison.OrdinalIgnoreCase) &&
            Path.GetPathRoot(dir) != dir;

        public static bool HasArg(string[] args, string name) =>
            args.Any(a => a.Equals(name, StringComparison.OrdinalIgnoreCase));

        /// <summary>Protokoll für die stille Installation: %TEMP%\WomOffice-Setup.log</summary>
        public static void Log(string text)
        {
            try
            {
                File.AppendAllText(Path.Combine(Path.GetTempPath(), "WomOffice-Setup.log"),
                    DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "  " + text + Environment.NewLine);
            }
            catch { }
        }

        static Process[] Running() => ProcessNames.SelectMany(Process.GetProcessesByName).ToArray();

        /// <summary>Beendet laufende WomText-/WomCalc-Fenster ohne Rückfrage (nur für /quiet).</summary>
        public static void CloseRunningAppQuiet()
        {
            foreach (var p in Running())
            {
                try
                {
                    p.CloseMainWindow();
                    if (!p.WaitForExit(6000)) { p.Kill(); p.WaitForExit(3000); }
                }
                catch { }
            }
        }

        public static string ArgValue(string[] args, string name)
        {
            var i = Array.FindIndex(args, a => a.Equals(name, StringComparison.OrdinalIgnoreCase));
            return i >= 0 && i + 1 < args.Length ? args[i + 1] : null;
        }

        /// <summary>Für /update: auf das Ende des aufrufenden Programms warten (max. 3 Minuten). Laufen danach noch
        /// weitere Fenster, wird der Benutzer gebeten, sie zu schließen (nichts wird ohne Rückfrage beendet).</summary>
        /// <returns>false = Benutzer hat abgebrochen</returns>
        public static bool WaitForApp(string[] args)
        {
            if (int.TryParse(ArgValue(args, "/pid"), out var pid))
            {
                try { using (var p = Process.GetProcessById(pid)) p.WaitForExit(180000); }
                catch (ArgumentException) { } // schon beendet
            }
            for (var i = 0; i < 20 && Running().Length > 0; i++) Thread.Sleep(500);
            while (Running().Length > 0)
            {
                if (MessageBox.Show("WomOffice ist noch in einem anderen Fenster geöffnet.\n\nBitte speichern und schließen Sie alle Fenster von WomOffice und klicken Sie dann auf „Wiederholen“.",
                        "WomOffice-Update", MessageBoxButtons.RetryCancel, MessageBoxIcon.Information) != DialogResult.Retry)
                    return false;
            }
            Thread.Sleep(500); // Windows gibt die Datei-Sperren manchmal einen Moment später frei
            return true;
        }

        /// <returns>true = hier weitermachen; false = die TEMP-Kopie hat übernommen (childExit = deren Exit-Code bei /quiet)</returns>
        public static bool RelaunchFromTemp(string[] args, out string dir, out int childExit)
        {
            childExit = 0;
            if (args.Length >= 2 && args[0] == "/run")
            {
                dir = args[1];
                return true;
            }

            var self = Application.ExecutablePath;
            var selfDir = Path.GetDirectoryName(self);
            dir = File.Exists(Path.Combine(selfDir, TextExe)) ? selfDir : InstalledDir() ?? DefaultDir;

            try
            {
                var tmp = Path.Combine(Path.GetTempPath(), "WomOffice-Deinstallation-" + Guid.NewGuid().ToString("N").Substring(0, 8) + ".exe");
                File.Copy(self, tmp);
                var extra = string.Concat(args.Select(a => " \"" + a + "\""));
                var child = Process.Start(new ProcessStartInfo(tmp, "/run \"" + dir + "\"" + extra) { UseShellExecute = false });
                // Bei /quiet auf die Kopie warten, damit der Aufrufer den echten Exit-Code bekommt
                if (HasArg(args, "/quiet")) { child.WaitForExit(); childExit = child.ExitCode; }
                return false;
            }
            catch
            {
                return true; // notfalls direkt hier weitermachen
            }
        }

        public static void CreateShortcut(string lnk, string target, string description, string icon = null, string args = null)
        {
            var type = Type.GetTypeFromProgID("WScript.Shell");
            dynamic shell = Activator.CreateInstance(type);
            try
            {
                dynamic sc = shell.CreateShortcut(lnk);
                sc.TargetPath = target;
                if (args != null) sc.Arguments = args;
                sc.WorkingDirectory = Path.GetDirectoryName(target);
                sc.Description = description;
                if (icon != null) sc.IconLocation = icon + ",0";
                sc.Save();
                Marshal.FinalReleaseComObject(sc);
            }
            finally { Marshal.FinalReleaseComObject(shell); }
        }

        public static void TryDelete(string file)
        {
            for (var i = 0; i < 10; i++)
            {
                try
                {
                    if (File.Exists(file)) File.Delete(file);
                    return;
                }
                catch when (i < 9) { Thread.Sleep(300); }
            }
        }

        public static void TryDeleteDir(string dir)
        {
            for (var i = 0; i < 10; i++)
            {
                try
                {
                    if (Directory.Exists(dir)) Directory.Delete(dir, true);
                    return;
                }
                catch when (i < 9) { Thread.Sleep(300); }
            }
        }

        /// <summary>Beendet laufende Programme nach Rückfrage.</summary>
        public static bool CloseRunningApp(IWin32Window owner, string title)
        {
            var procs = Running();
            if (procs.Length == 0) return true;
            if (MessageBox.Show(owner, "WomText oder WomCalc ist noch geöffnet und wird dafür geschlossen.\n\nBitte speichern Sie vorher Ihre Dokumente.",
                    title, MessageBoxButtons.OKCancel, MessageBoxIcon.Information) != DialogResult.OK)
                return false;
            foreach (var p in procs)
            {
                try
                {
                    p.CloseMainWindow();
                    if (!p.WaitForExit(6000)) { p.Kill(); p.WaitForExit(3000); }
                }
                catch { }
            }
            return true;
        }
    }

    // ===================================================================== Fortschrittsbalken

    class FlatProgress : Control
    {
        int _value;
        public int Value { get => _value; set { _value = Math.Max(0, Math.Min(100, value)); Invalidate(); } }

        public FlatProgress()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Parent?.BackColor ?? Color.White);
            var r = new RectangleF(0, 0, Width - 1, Height - 1);
            using (var path = SetupForm.Rounded(r, r.Height / 2))
            using (var b = new SolidBrush(SetupForm.Line)) g.FillPath(b, path);
            if (_value > 0)
            {
                var w = Math.Max(r.Height, r.Width * _value / 100f);
                var fr = new RectangleF(0, 0, w, r.Height);
                using (var path = SetupForm.Rounded(fr, r.Height / 2))
                using (var b = new LinearGradientBrush(new RectangleF(0, 0, Math.Max(1, w), r.Height + 1), SetupForm.AccentDark, SetupForm.Accent, 0f))
                    g.FillPath(b, path);
            }
        }
    }

    // ===================================================================== Assistent

    class SetupForm : Form
    {
#if UNINSTALLER
        const bool Uninstaller = true;
#else
        const bool Uninstaller = false;
#endif
        public static readonly Color Accent = Color.FromArgb(31, 181, 201);
        public static readonly Color AccentDark = Color.FromArgb(19, 138, 156);
        public static readonly Color Ink = Color.FromArgb(11, 27, 46);
        public static readonly Color InkSoft = Color.FromArgb(91, 107, 125);
        public static readonly Color Line = Color.FromArgb(220, 227, 235);
        public static readonly Color Steel = Color.FromArgb(169, 182, 196);
        public static readonly Color PageBg = Color.FromArgb(242, 245, 249);
        public static readonly Color Danger = Color.FromArgb(200, 54, 74);
        public static readonly Color DangerDark = Color.FromArgb(160, 38, 56);

        const int HeaderH = 150, FooterH = 66;

        readonly float _k;
        readonly string _dir;
        readonly Image _logo, _icoText, _icoTab;
        readonly Font _fTitle, _fSub, _fBrand, _fHead, _fText, _fSmall;
        Panel _pageMain, _pageWork, _pageDone;
        Button _btnPrimary, _btnCancel;
        Label _lblStatus;
        FlatProgress _progress;
        #if UNINSTALLER
        CheckBox _chkData;
#else
        CheckBox _chkDesktop, _chkAssoc, _chkStart, _chkStartTab, _chkGuide;
#endif
        bool _working, _done;

        int S(float v) => (int)Math.Round(v * _k);

        public SetupForm(string dir)
        {
            _dir = dir;
            using (var g = CreateGraphics()) _k = g.DpiX / 96f;

            AutoScaleMode = AutoScaleMode.None;
            Font = new Font("Segoe UI", 9.75f);
            _fTitle = new Font("Segoe UI Semibold", 25f);
            _fSub = new Font("Segoe UI", 12f);
            _fBrand = new Font("Segoe UI Semibold", 7.5f);
            _fHead = new Font("Segoe UI Semibold", 14f);
            _fText = new Font("Segoe UI", 10.5f);
            _fSmall = new Font("Segoe UI", 8.75f);

            Text = Uninstaller ? "WomOffice entfernen" : "WomOffice installieren";
            FormBorderStyle = FormBorderStyle.FixedSingle;
            MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(S(640), S(470));
            BackColor = Color.White;
            DoubleBuffered = true;

            var asm = Assembly.GetExecutingAssembly();
            using (var s = asm.GetManifestResourceStream("app.ico")) Icon = new Icon(s);
            using (var s = asm.GetManifestResourceStream("logo.png"))
            using (var img = Image.FromStream(s)) _logo = new Bitmap(img);
            using (var s = asm.GetManifestResourceStream("text.png"))
            using (var img = Image.FromStream(s)) _icoText = new Bitmap(img);
            using (var s = asm.GetManifestResourceStream("tabelle.png"))
            using (var img = Image.FromStream(s)) _icoTab = new Bitmap(img);

            BuildUi();
            FormClosing += (_, e) => { if (_working) e.Cancel = true; };
#if UNINSTALLER
            FormClosed += (_, __) => DeleteSelfLater();
#endif
        }

        // ------------------------------------------------------------- Aufbau

        Panel NewPage()
        {
            var p = new Panel
            {
                Location = new Point(0, S(HeaderH)),
                Size = new Size(ClientSize.Width, ClientSize.Height - S(HeaderH) - S(FooterH)),
                BackColor = Color.White,
                Visible = false
            };
            Controls.Add(p);
            return p;
        }

        Label AddLabel(Control parent, string text, Font font, Color color, int x, ref int y, int gapAfter)
        {
            var l = new Label
            {
                Text = text, Font = font, ForeColor = color, AutoSize = true,
                MaximumSize = new Size(parent.Width - x - S(36), 0),
                Location = new Point(x, y), BackColor = Color.Transparent
            };
            parent.Controls.Add(l);
            y += l.PreferredHeight + gapAfter;
            return l;
        }

        CheckBox AddCheck(Control parent, string text, bool isChecked, int x, ref int y, int gapAfter)
        {
            var c = new CheckBox
            {
                Text = text, Checked = isChecked, AutoSize = true, Font = _fText, ForeColor = Ink,
                Location = new Point(x, y), Cursor = Cursors.Hand
            };
            parent.Controls.Add(c);
            y += c.PreferredSize.Height + gapAfter;
            return c;
        }

        Button NewButton(string text, bool primary)
        {
            var b = new Button
            {
                Text = text, FlatStyle = FlatStyle.Flat, Size = new Size(S(140), S(38)), Cursor = Cursors.Hand,
                Font = primary ? new Font("Segoe UI Semibold", 10f) : new Font("Segoe UI", 10f), UseVisualStyleBackColor = false
            };
            if (primary)
            {
                var c = Uninstaller ? Danger : Accent;
                b.BackColor = c;
                b.ForeColor = Color.White;
                b.FlatAppearance.BorderSize = 0;
                b.FlatAppearance.MouseOverBackColor = Uninstaller ? DangerDark : AccentDark;
                b.FlatAppearance.MouseDownBackColor = Uninstaller ? DangerDark : AccentDark;
            }
            else
            {
                b.BackColor = Color.White;
                b.ForeColor = Ink;
                b.FlatAppearance.BorderColor = Line;
                b.FlatAppearance.MouseOverBackColor = Color.FromArgb(230, 235, 241);
            }
            Controls.Add(b);
            return b;
        }

        void BuildUi()
        {
            var x = S(40);

            // --- Startseite
            _pageMain = NewPage();
            var y = S(26);
#if UNINSTALLER
            var installed = Directory.Exists(_dir) && File.Exists(Path.Combine(_dir, Info.TextExe));
            AddLabel(_pageMain, "WomText und WomCalc von diesem PC entfernen?", _fHead, Ink, x, ref y, S(8));
            AddLabel(_pageMain, installed
                    ? "Die Programme und ihre Verknüpfungen werden entfernt. Ihre Briefe und Tabellen bleiben selbstverständlich erhalten."
                    : "WomOffice scheint nicht (mehr) installiert zu sein. Sie können trotzdem fortfahren, um Reste zu entfernen.",
                _fText, InkSoft, x, ref y, S(18));
            _chkData = AddCheck(_pageMain, "Auch meine Einstellungen löschen", false, x, ref y, S(2));
            AddLabel(_pageMain, "Gespeicherter Briefabsender und die Liste der zuletzt geöffneten Dateien. Ihre Dokumente werden nie gelöscht.",
                _fSmall, InkSoft, x + S(20), ref y, S(12));
#else
            var oldVersion = Info.InstalledVersion();
            AddLabel(_pageMain, oldVersion == null ? "Willkommen!" : "WomOffice aktualisieren", _fHead, Ink, x, ref y, S(8));
            AddLabel(_pageMain, oldVersion == null
                    ? "Dieser Assistent installiert WomText (Briefe und Dokumente) und WomCalc (Tabellen mit Formeln). Beide öffnen auch Word- und Excel-Dateien. Administratorrechte sind nicht nötig."
                    : $"WomOffice {oldVersion} ist bereits installiert und wird auf Version {Info.Version} gebracht. Ihre Einstellungen bleiben erhalten.",
                _fText, InkSoft, x, ref y, S(14));
            _chkDesktop = AddCheck(_pageMain, "Verknüpfungen auf dem Desktop anlegen", oldVersion == null || File.Exists(Info.DesktopText), x, ref y, S(4));
            _chkAssoc = AddCheck(_pageMain, "Word- und Excel-Dateien (.docx, .xlsx) mit WomText und WomCalc öffnen", true, x, ref y, S(12));
            AddLabel(_pageMain, "Installationsordner:  " + _dir, _fSmall, Steel, x, ref y, 0);
#endif
            // --- Arbeitsseite
            _pageWork = NewPage();
            y = S(40);
            AddLabel(_pageWork, Uninstaller ? "WomOffice wird entfernt …" : "WomOffice wird installiert …", _fHead, Ink, x, ref y, S(18));
            _progress = new FlatProgress { Location = new Point(x, y), Size = new Size(_pageWork.Width - 2 * x, S(10)) };
            _pageWork.Controls.Add(_progress);
            y += S(22);
            _lblStatus = AddLabel(_pageWork, "Vorbereitung …", _fText, InkSoft, x, ref y, 0);

            // --- Fertig-Seite (mit gemaltem Haken)
            _pageDone = NewPage();
            _pageDone.Paint += PaintCheckmark;
            var tx = x + S(70);
            y = S(28);
#if UNINSTALLER
            AddLabel(_pageDone, "WomOffice wurde entfernt.", _fHead, Ink, tx, ref y, S(8));
            AddLabel(_pageDone, "Danke, dass Sie WomText und WomCalc benutzt haben!", _fText, InkSoft, tx, ref y, 0);
#else
            AddLabel(_pageDone, "WomText und WomCalc sind bereit!", _fHead, Ink, tx, ref y, S(8));
            AddLabel(_pageDone, "Sie finden beide Programme ab jetzt im Startmenü. Word- und Excel-Dateien öffnen Sie einfach per Doppelklick.",
                _fText, InkSoft, tx, ref y, S(14));
            _chkStart = AddCheck(_pageDone, "WomText jetzt starten", oldVersion == null, tx, ref y, S(4));
            _chkStartTab = AddCheck(_pageDone, "WomCalc jetzt starten", false, tx, ref y, S(4));
            _chkGuide = AddCheck(_pageDone, "Anleitung öffnen", oldVersion == null, tx, ref y, 0);
#endif
            // --- Knöpfe
            var by = ClientSize.Height - S(FooterH) + (S(FooterH) - S(38)) / 2;
#if UNINSTALLER
            _btnPrimary = NewButton("Deinstallieren", true);
#else
            _btnPrimary = NewButton(oldVersion == null ? "Installieren" : "Aktualisieren", true);
#endif
            _btnPrimary.Location = new Point(ClientSize.Width - S(40) - _btnPrimary.Width, by);
            _btnPrimary.Click += Primary_Click;
            _btnCancel = NewButton("Abbrechen", false);
            _btnCancel.Location = new Point(_btnPrimary.Left - S(10) - _btnCancel.Width, by);
            _btnCancel.Click += (_, __) => Close();
            AcceptButton = _btnPrimary;
            CancelButton = _btnCancel;

            _pageMain.Visible = true;
        }

        // ------------------------------------------------------------- Zeichnen

        public static GraphicsPath Rounded(RectangleF r, float radius)
        {
            var p = new GraphicsPath();
            var d = Math.Min(radius * 2, Math.Min(r.Width, r.Height));
            if (d <= 0) { p.AddRectangle(r); return p; }
            p.AddArc(r.X, r.Y, d, d, 180, 90);
            p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            p.CloseFigure();
            return p;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;

            // Kopf im Look des Schildes
            var hr = new Rectangle(0, 0, ClientSize.Width, S(HeaderH));
            using (var br = new LinearGradientBrush(hr, Color.FromArgb(16, 44, 86), Color.FromArgb(7, 19, 40), 60f))
                g.FillRectangle(br, hr);

            // Sechseck-Leiterbahnen, nach rechts kräftiger
            var r = S(17);
            var h = (float)(Math.Sqrt(3) * r);
            for (float cx = 0, col = 0; cx < hr.Width + r; cx += r * 1.5f, col++)
            {
                var alpha = (int)(12 + 48 * cx / hr.Width);
                using (var pen = new Pen(Color.FromArgb(alpha, 95, 160, 230), Math.Max(1f, _k * 0.9f)))
                {
                    for (var cy = (col % 2 == 0 ? 0 : h / 2) - h; cy < hr.Height + h; cy += h)
                    {
                        var pts = Enumerable.Range(0, 6).Select(i =>
                            new PointF(cx + r * (float)Math.Cos(Math.PI / 3 * i), cy + r * (float)Math.Sin(Math.PI / 3 * i))).ToArray();
                        g.DrawPolygon(pen, pts);
                    }
                }
            }

            // Stahlkante unter dem Kopf
            var edge = new Rectangle(0, hr.Bottom - S(3), hr.Width, S(3));
            using (var br = new LinearGradientBrush(edge, Color.Gray, Color.Gray, 0f))
            {
                br.InterpolationColors = new ColorBlend
                {
                    Colors = new[] { Color.FromArgb(110, 124, 140), Color.FromArgb(233, 238, 243), Color.FromArgb(110, 124, 140) },
                    Positions = new[] { 0f, 0.5f, 1f }
                };
                g.FillRectangle(br, edge);
            }

            g.DrawImage(_logo, new Rectangle(S(32), S(14), S(120), S(120)));
            TextRenderer.DrawText(g, "WomOffice", _fTitle, new Point(S(164), S(30)), Color.White);
            g.DrawImage(_icoText, new Rectangle(ClientSize.Width - S(186), S(34), S(80), S(80)));
            g.DrawImage(_icoTab, new Rectangle(ClientSize.Width - S(98), S(34), S(80), S(80)));
            TextRenderer.DrawText(g, Uninstaller ? "Deinstallation" : "Installation  ·  Version " + Info.Version, _fSub,
                new Point(S(168), S(80)), Steel);
            TextRenderer.DrawText(g, "CHRISTIAN POLLAK", _fBrand, new Point(S(169), S(108)), Color.FromArgb(127, 147, 170));

            // Fußleiste
            var fy = ClientSize.Height - S(FooterH);
            using (var b = new SolidBrush(PageBg)) g.FillRectangle(b, 0, fy, ClientSize.Width, S(FooterH));
            using (var p = new Pen(Line)) g.DrawLine(p, 0, fy, ClientSize.Width, fy);
        }

        void PaintCheckmark(object sender, PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var c = new Rectangle(S(40), S(26), S(52), S(52));
            using (var b = new SolidBrush(Accent)) g.FillEllipse(b, c);
            using (var p = new Pen(Color.White, S(4)) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round })
                g.DrawLines(p, new[]
                {
                    new PointF(c.X + c.Width * 0.27f, c.Y + c.Height * 0.52f),
                    new PointF(c.X + c.Width * 0.44f, c.Y + c.Height * 0.68f),
                    new PointF(c.X + c.Width * 0.74f, c.Y + c.Height * 0.36f)
                });
        }

        // ------------------------------------------------------------- Ablauf

        void ShowPage(Panel p)
        {
            foreach (var page in new[] { _pageMain, _pageWork, _pageDone }) page.Visible = page == p;
        }

        async void Primary_Click(object sender, EventArgs e)
        {
            if (_done)
            {
#if !UNINSTALLER
                try
                {
                    if (_chkStart.Checked)
                        Process.Start(new ProcessStartInfo(Path.Combine(_dir, Info.TextExe)) { UseShellExecute = true, WorkingDirectory = _dir });
                    if (_chkStartTab.Checked)
                        Process.Start(new ProcessStartInfo(Path.Combine(_dir, Info.TabelleExe)) { UseShellExecute = true, WorkingDirectory = _dir });
                    if (_chkGuide.Checked)
                        Process.Start(new ProcessStartInfo(Path.Combine(_dir, Info.GuideFile)) { UseShellExecute = true });
                }
                catch { }
#endif
                Close();
                return;
            }
            if (_working) return;

#if UNINSTALLER
            if (_chkData.Checked && MessageBox.Show(this,
                    "Ihr gespeicherter Briefabsender und die Liste der zuletzt geöffneten Dateien werden gelöscht. Ihre Dokumente bleiben erhalten.\n\nFortfahren?",
                    Text, MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
                return;
            var deleteData = _chkData.Checked;
#else
            var desktop = _chkDesktop.Checked;
            var assoc = _chkAssoc.Checked;
#endif
            if (!Info.CloseRunningApp(this, Text)) return;

            _working = true;
            _btnPrimary.Enabled = false;
            _btnCancel.Enabled = false;
            ShowPage(_pageWork);

            var progress = new Progress<Tuple<int, string>>(t => { _progress.Value = t.Item1; _lblStatus.Text = t.Item2; });
            try
            {
#if UNINSTALLER
                await Task.Run(() => Uninstall(_dir, progress, deleteData));
#else
                await Task.Run(() => Install(_dir, progress, desktop, assoc));
#endif
                await Task.Delay(400);
                _done = true;
                ShowPage(_pageDone);
                _btnPrimary.Text = Uninstaller ? "Schließen" : "Fertig";
                _btnPrimary.Enabled = true;
                _btnCancel.Visible = false;
                _btnPrimary.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, (Uninstaller ? "Die Deinstallation" : "Die Installation") + " ist fehlgeschlagen:\n\n" + ex.Message,
                    Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
                ShowPage(_pageMain);
                _btnPrimary.Enabled = true;
                _btnCancel.Enabled = true;
            }
            finally { _working = false; }
        }

        static void Report(IProgress<Tuple<int, string>> p, int percent, string text) => p?.Report(Tuple.Create(percent, text));

#if !UNINSTALLER
        internal static void Install(string dir, IProgress<Tuple<int, string>> p, bool desktop, bool assoc)
        {
            Report(p, 2, "Ordner wird vorbereitet …");
            Directory.CreateDirectory(dir);

            var asm = Assembly.GetExecutingAssembly();
            var names = asm.GetManifestResourceNames().Where(n => n.StartsWith("payload/")).ToArray();
            if (names.Length == 0) throw new InvalidOperationException("Das Installationspaket ist unvollständig.");

            long total = 0, done = 0;
            foreach (var n in names) using (var s = asm.GetManifestResourceStream(n)) total += s.Length * (n.EndsWith(Info.PayloadExe) ? 2 : 1);

            var buffer = new byte[1 << 20];
            foreach (var n in names)
            {
                var name = n.Substring("payload/".Length);
                // Das Programm wird zweimal abgelegt: als WomText.exe und als WomCalc.exe
                var targets = name == Info.PayloadExe ? new[] { Info.TextExe, Info.TabelleExe } : new[] { name };
                foreach (var t in targets)
                {
                    var target = Path.Combine(dir, t);
                    var tmp = target + ".neu";
                    using (var src = asm.GetManifestResourceStream(n))
                    using (var dst = File.Create(tmp))
                    {
                        int read;
                        while ((read = src.Read(buffer, 0, buffer.Length)) > 0)
                        {
                            dst.Write(buffer, 0, read);
                            done += read;
                            Report(p, 5 + (int)(done * 78 / Math.Max(1, total)), "Dateien werden kopiert: " + t);
                        }
                    }
                    Info.TryDelete(target);
                    File.Move(tmp, target);
                }
            }

            // Frühere Testversion hieß „WomTabelle“ – Reste entfernen
            foreach (var old in new[] { Path.Combine(dir, "WomTabelle.exe"), Info.StartMenuTabelle.Replace("WomCalc", "WomTabelle"), Info.DesktopTabelle.Replace("WomCalc", "WomTabelle") })
                Info.TryDelete(old);

            Report(p, 86, "Verknüpfungen werden angelegt …");
            var text = Path.Combine(dir, Info.TextExe);
            var tab = Path.Combine(dir, Info.TabelleExe);
            // Beide exe-Dateien sind identisch – das jeweilige Symbol kommt aus der eigenen .ico-Datei
            var icoText = File.Exists(Path.Combine(dir, "text.ico")) ? Path.Combine(dir, "text.ico") : text;
            var icoTab = File.Exists(Path.Combine(dir, "tabelle.ico")) ? Path.Combine(dir, "tabelle.ico") : tab;
            Info.CreateShortcut(Info.StartMenuText, text, "Briefe und Dokumente schreiben", icoText);
            Info.CreateShortcut(Info.StartMenuTabelle, tab, "Tabellen mit Formeln", icoTab);
            var guide = Path.Combine(dir, Info.GuideFile);
            if (File.Exists(guide)) Info.CreateShortcut(Info.StartMenuGuideLink, guide, "Anleitung zu WomText und WomCalc");
            if (desktop)
            {
                Info.TryDelete(Info.DesktopText); Info.TryDelete(Info.DesktopTabelle);   // neu anlegen, damit Windows das Symbol auffrischt
                Info.CreateShortcut(Info.DesktopText, text, "Briefe und Dokumente schreiben", icoText);
                Info.CreateShortcut(Info.DesktopTabelle, tab, "Tabellen mit Formeln", icoTab);
            }
            else { Info.TryDelete(Info.DesktopText); Info.TryDelete(Info.DesktopTabelle); }

            Report(p, 92, "Dateitypen werden angemeldet …");
            Assoc.Register(dir, assoc);

            Report(p, 96, "WomOffice wird in Windows eingetragen …");
            using (var k = Registry.CurrentUser.CreateSubKey(Info.RegKey))
            {
                k.SetValue("DisplayName", "WomOffice (WomText und WomCalc)");
                k.SetValue("DisplayVersion", Info.Version);
                k.SetValue("Publisher", Info.Publisher);
                k.SetValue("DisplayIcon", icoText);
                k.SetValue("InstallLocation", dir);
                k.SetValue("UninstallString", "\"" + Path.Combine(dir, Info.UninstallExe) + "\"");
                k.SetValue("QuietUninstallString", "\"" + Path.Combine(dir, Info.UninstallExe) + "\" /quiet");
                k.SetValue("InstallDate", DateTime.Now.ToString("yyyyMMdd"));
                k.SetValue("EstimatedSize", (int)(total / 1024), RegistryValueKind.DWord);
                k.SetValue("NoModify", 1, RegistryValueKind.DWord);
                k.SetValue("NoRepair", 1, RegistryValueKind.DWord);
            }
            Report(p, 100, "Fertig.");
        }
#else
        internal static void Uninstall(string dir, IProgress<Tuple<int, string>> p, bool deleteData)
        {
            Report(p, 10, "Verknüpfungen werden entfernt …");
            foreach (var l in new[] { Info.StartMenuText, Info.StartMenuTabelle, Info.StartMenuGuideLink, Info.DesktopText, Info.DesktopTabelle })
                Info.TryDelete(l);

            Report(p, 25, "Dateitypen werden abgemeldet …");
            Assoc.Unregister();

            Report(p, 45, "Programmdateien werden entfernt …");
            if (Info.IsSafeAppDir(dir)) Info.TryDeleteDir(dir);
            else
                foreach (var f in new[] { Info.TextExe, Info.TabelleExe, Info.UninstallExe, Info.GuideFile, "text.ico", "tabelle.ico" })
                    Info.TryDelete(Path.Combine(dir, f));

            if (deleteData)
            {
                Report(p, 80, "Persönliche Einstellungen werden gelöscht …");
                Info.TryDeleteDir(Info.DataDir);
            }

            Report(p, 95, "Eintrag in Windows wird entfernt …");
            try { Registry.CurrentUser.DeleteSubKeyTree(Info.RegKey, false); } catch { }

            if (Directory.Exists(dir) && Info.IsSafeAppDir(dir))
                throw new IOException("Einige Dateien sind noch in Benutzung. Bitte den PC neu starten und erneut versuchen.");
            Report(p, 100, "Fertig.");
        }

        internal static void DeleteSelfLater()
        {
            var self = Application.ExecutablePath;
            if (!self.StartsWith(Path.GetTempPath(), StringComparison.OrdinalIgnoreCase)) return;
            try
            {
                Process.Start(new ProcessStartInfo("cmd.exe", "/c ping 127.0.0.1 -n 3 >nul & del /f /q \"" + self + "\"")
                {
                    CreateNoWindow = true, UseShellExecute = false, WindowStyle = ProcessWindowStyle.Hidden
                });
            }
            catch { }
        }
#endif
    }

    // ===================================================================== Dateitypen

    /// <summary>
    /// Meldet WomText (.docx, .rtf) und WomCalc (.xlsx, .csv) für den Benutzer an: „Öffnen mit“, Symbol,
    /// Eintrag unter Einstellungen › Apps › Standard-Apps. Mit makeDefault werden sie Standard, sofern der
    /// Benutzer noch nichts anderes ausgewählt hat (Windows lässt eine bewusste Wahl unangetastet).
    /// </summary>
    static class Assoc
    {
        const string Classes = @"Software\Classes\";
        static readonly (string progId, string exe, string ico, string type, string[] exts)[] Apps =
        {
            ("WomOffice.Text", Info.TextExe, "text.ico", "Dokument", new[] { ".docx", ".rtf" }),
            ("WomOffice.Tabelle", Info.TabelleExe, "tabelle.ico", "Tabelle", new[] { ".xlsx", ".xlsm", ".csv" }),
        };

        [DllImport("shell32.dll")]
        static extern void SHChangeNotify(int eventId, int flags, IntPtr item1, IntPtr item2);

        public static void Register(string dir, bool makeDefault)
        {
            var hkcu = Registry.CurrentUser;
            foreach (var (progId, exe, ico, type, exts) in Apps)
            {
                var exePath = Path.Combine(dir, exe);
                var icon = File.Exists(Path.Combine(dir, ico)) ? Path.Combine(dir, ico) : exePath + ",0";
                var appName = Path.GetFileNameWithoutExtension(exe);
                using (var k = hkcu.CreateSubKey(Classes + progId))
                {
                    k.SetValue("", appName + "-" + type);
                    k.SetValue("FriendlyTypeName", appName + "-" + type);
                    using (var i = k.CreateSubKey("DefaultIcon")) i.SetValue("", icon);
                    using (var c = k.CreateSubKey(@"shell\open\command")) c.SetValue("", "\"" + exePath + "\" \"%1\"");
                }
                using (var a = hkcu.CreateSubKey(Classes + @"Applications\" + exe))
                {
                    a.SetValue("FriendlyAppName", appName);
                    using (var c = a.CreateSubKey(@"shell\open\command")) c.SetValue("", "\"" + exePath + "\" \"%1\"");
                    using (var st = a.CreateSubKey("SupportedTypes")) foreach (var e in exts) st.SetValue(e, "");
                }
                var capPath = @"Software\WomOffice\" + appName + @"\Capabilities";
                using (var cap = hkcu.CreateSubKey(capPath))
                {
                    cap.SetValue("ApplicationName", appName);
                    cap.SetValue("ApplicationDescription", type == "Dokument" ? "Briefe und Dokumente schreiben" : "Tabellen mit Formeln");
                    cap.SetValue("ApplicationIcon", icon);
                    using (var fa = cap.CreateSubKey("FileAssociations")) foreach (var e in exts) fa.SetValue(e, progId);
                }
                using (var reg = hkcu.CreateSubKey(@"Software\RegisteredApplications")) reg.SetValue(appName, capPath);

                foreach (var e in exts)
                {
                    using (var ek = hkcu.CreateSubKey(Classes + e))
                    {
                        using (var ow = ek.CreateSubKey("OpenWithProgids")) ow.SetValue(progId, new byte[0], RegistryValueKind.None);
                        if (makeDefault) ek.SetValue("", progId);
                    }
                }
            }
            Notify();
        }

        public static void Unregister()
        {
            var hkcu = Registry.CurrentUser;
            foreach (var (progId, exe, _, _, exts) in Apps)
            {
                var appName = Path.GetFileNameWithoutExtension(exe);
                Try(() => hkcu.DeleteSubKeyTree(Classes + progId, false));
                Try(() => hkcu.DeleteSubKeyTree(Classes + @"Applications\" + exe, false));
                Try(() => { using (var reg = hkcu.OpenSubKey(@"Software\RegisteredApplications", true)) reg?.DeleteValue(appName, false); });
                foreach (var e in exts)
                    Try(() =>
                    {
                        using (var ek = hkcu.OpenSubKey(Classes + e, true))
                        {
                            if (ek == null) return;
                            using (var ow = ek.OpenSubKey("OpenWithProgids", true)) ow?.DeleteValue(progId, false);
                            if (string.Equals(ek.GetValue("") as string, progId, StringComparison.OrdinalIgnoreCase)) ek.DeleteValue("", false);
                        }
                    });
            }
            Try(() => hkcu.DeleteSubKeyTree(@"Software\WomOffice", false));
            Notify();
        }

        static void Try(Action a) { try { a(); } catch { } }

        static void Notify()
        {
            try { SHChangeNotify(0x08000000, 0, IntPtr.Zero, IntPtr.Zero); } catch { } // SHCNE_ASSOCCHANGED
        }
    }
}
