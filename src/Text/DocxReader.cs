using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using W = DocumentFormat.OpenXml.Wordprocessing;
using WpfParagraph = System.Windows.Documents.Paragraph;
using WpfRun = System.Windows.Documents.Run;
using WpfTable = System.Windows.Documents.Table;
using WpfTableRow = System.Windows.Documents.TableRow;
using WpfTableCell = System.Windows.Documents.TableCell;
using WpfList = System.Windows.Documents.List;
using WpfHyperlink = System.Windows.Documents.Hyperlink;

namespace WomOffice.Text;

/// <summary>Seitenformat in WPF-Einheiten (1/96 Zoll).</summary>
public class PageSetup
{
    public double Width = Units.A4W, Height = Units.A4H;
    public double Left = 25 * Units.Mm, Right = 20 * Units.Mm, Top = 25 * Units.Mm, Bottom = 20 * Units.Mm;
    public Thickness Padding => new(Left, Top, Right, Bottom);
    public PageSetup Clone() => (PageSetup)MemberwiseClone();
}

/// <summary>Zusatzinfo an einem Absatz: Formatvorlage (für Word) und ursprünglicher Zeilenabstand.</summary>
public sealed record ParaTag(string? Style, double? LineAuto = null);

/// <summary>Originalbytes eines Bildes, damit es beim Speichern unverändert bleibt.</summary>
public sealed record ImageData(byte[] Bytes);

/// <summary>Liest .docx in ein FlowDocument (Text, Formatierung, Listen, Tabellen, Bilder).</summary>
public class DocxReader
{
    public PageSetup Page { get; } = new();
    /// <summary>Elemente, die nicht dargestellt werden können (Textfelder, Fußnoten …)</summary>
    public List<string> Unsupported { get; } = new();

    MainDocumentPart _main = null!;
    readonly Dictionary<string, (Fmt run, PFmt para, string? basedOn, string? name, string type)> _styles = new();
    readonly Dictionary<string, (Fmt run, PFmt para)> _resolved = new();
    Fmt _defRun = new();
    PFmt _defPara = new();
    string? _defaultParaStyle;
    string _minorFont = "Calibri", _majorFont = "Calibri Light";
    bool _pendingPageBreak;

    public static FlowDocument Load(string file, out DocxReader reader)
    {
        reader = new DocxReader();
        using var doc = WordprocessingDocument.Open(file, false);
        return reader.Read(doc);
    }

    // ------------------------------------------------------------ Formatierung

    public sealed class Fmt
    {
        public bool? Bold, Italic, Underline, Strike, Caps;
        public double? SizePt;
        public string? Font, Color, Back, VertAlign;

        public Fmt Over(Fmt? o) => o == null ? this : new Fmt
        {
            Bold = o.Bold ?? Bold, Italic = o.Italic ?? Italic, Underline = o.Underline ?? Underline, Strike = o.Strike ?? Strike, Caps = o.Caps ?? Caps,
            SizePt = o.SizePt ?? SizePt, Font = o.Font ?? Font, Color = o.Color ?? Color, Back = o.Back ?? Back, VertAlign = o.VertAlign ?? VertAlign
        };
    }

    public sealed class PFmt
    {
        public string? Align;
        public double? Left, Right, FirstLine, Before, After, Line;
        public string? LineRule;
        public bool? PageBreak;
        public int? NumId, Ilvl;

        public PFmt Over(PFmt? o) => o == null ? this : new PFmt
        {
            Align = o.Align ?? Align, Left = o.Left ?? Left, Right = o.Right ?? Right, FirstLine = o.FirstLine ?? FirstLine,
            Before = o.Before ?? Before, After = o.After ?? After, Line = o.Line ?? Line, LineRule = o.Line != null ? o.LineRule : LineRule,
            PageBreak = o.PageBreak ?? PageBreak, NumId = o.NumId ?? NumId, Ilvl = o.Ilvl ?? Ilvl
        };
    }

    static bool? On(W.OnOffType? t) => t == null ? null : (t.Val == null || t.Val.Value);

    static double? Num(string? s) => double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out var d) ? d : null;

    static readonly Dictionary<string, string> HighlightHex = new(StringComparer.OrdinalIgnoreCase)
    {
        ["yellow"] = "FFFF00", ["green"] = "00FF00", ["cyan"] = "00FFFF", ["magenta"] = "FF00FF", ["blue"] = "0000FF", ["red"] = "FF0000",
        ["darkBlue"] = "000080", ["darkCyan"] = "008080", ["darkGreen"] = "008000", ["darkMagenta"] = "800080", ["darkRed"] = "800000",
        ["darkYellow"] = "808000", ["darkGray"] = "808080", ["lightGray"] = "C0C0C0", ["black"] = "000000", ["white"] = "FFFFFF"
    };
    public static IReadOnlyDictionary<string, string> Highlights => HighlightHex;

    Fmt ReadRun(OpenXmlElement? rPr)
    {
        var f = new Fmt();
        if (rPr == null) return f;
        f.Bold = On(rPr.GetFirstChild<W.Bold>());
        f.Italic = On(rPr.GetFirstChild<W.Italic>());
        f.Strike = On(rPr.GetFirstChild<W.Strike>()) ?? On(rPr.GetFirstChild<W.DoubleStrike>());
        f.Caps = On(rPr.GetFirstChild<W.Caps>());
        var u = rPr.GetFirstChild<W.Underline>();
        if (u != null) f.Underline = u.Val == null || (u.Val.InnerText ?? "") != "none";
        var sz = rPr.GetFirstChild<W.FontSize>();
        if (sz?.Val?.Value is { } s && Num(s) is { } hp) f.SizePt = hp / 2;
        var rf = rPr.GetFirstChild<W.RunFonts>();
        if (rf != null)
        {
            if (rf.Ascii?.Value is { Length: > 0 } a) f.Font = a;
            else if (rf.AsciiTheme != null) f.Font = rf.AsciiTheme.InnerText.StartsWith("major") ? _majorFont : _minorFont;
            else if (rf.HighAnsi?.Value is { Length: > 0 } h) f.Font = h;
        }
        var col = rPr.GetFirstChild<W.Color>();
        if (col?.Val?.Value is { } cv) f.Color = cv.Equals("auto", StringComparison.OrdinalIgnoreCase) ? "000000" : cv;
        var hl = rPr.GetFirstChild<W.Highlight>();
        if (hl?.Val?.InnerText is { } hlName && HighlightHex.TryGetValue(hlName, out var hx)) f.Back = hx;
        else if (rPr.GetFirstChild<W.Shading>()?.Fill?.Value is { } fill && !fill.Equals("auto", StringComparison.OrdinalIgnoreCase)) f.Back = fill;
        var va = rPr.GetFirstChild<W.VerticalTextAlignment>();
        if (va?.Val != null) f.VertAlign = va.Val.InnerText;
        return f;
    }

    PFmt ReadPara(W.ParagraphProperties? p, bool includeNumbering = true) => ReadParaEl(p, includeNumbering);

    PFmt ReadParaEl(OpenXmlElement? p, bool includeNumbering = true)
    {
        var f = new PFmt();
        if (p == null) return f;
        var jc = p.GetFirstChild<W.Justification>();
        if (jc?.Val != null) f.Align = jc.Val.InnerText;
        var ind = p.GetFirstChild<W.Indentation>();
        if (ind != null)
        {
            f.Left = Num(ind.Left?.Value ?? ind.Start?.Value);
            f.Right = Num(ind.Right?.Value ?? ind.End?.Value);
            if (Num(ind.FirstLine?.Value) is { } fl) f.FirstLine = fl;
            if (Num(ind.Hanging?.Value) is { } hg) f.FirstLine = -hg;
        }
        var sp = p.GetFirstChild<W.SpacingBetweenLines>();
        if (sp != null)
        {
            f.Before = Num(sp.Before?.Value);
            f.After = Num(sp.After?.Value);
            if (Num(sp.Line?.Value) is { } l) { f.Line = l; f.LineRule = sp.LineRule?.InnerText ?? "auto"; }
        }
        if (On(p.GetFirstChild<W.PageBreakBefore>()) is { } pb) f.PageBreak = pb;
        if (includeNumbering && p.GetFirstChild<W.NumberingProperties>() is { } np)
        {
            if (np.NumberingId?.Val?.Value is { } id) f.NumId = id;
            if (np.NumberingLevelReference?.Val?.Value is { } lv) f.Ilvl = lv;
        }
        return f;
    }

    (Fmt run, PFmt para) Style(string? id)
    {
        if (id == null || !_styles.ContainsKey(id)) return (new Fmt(), new PFmt());
        if (_resolved.TryGetValue(id, out var r)) return r;
        _resolved[id] = (new Fmt(), new PFmt()); // Schutz vor Endlosschleifen
        var s = _styles[id];
        (Fmt run, PFmt para) b = s.basedOn != null ? Style(s.basedOn) : (new Fmt(), new PFmt());
        var res = (b.run.Over(s.run), b.para.Over(s.para));
        _resolved[id] = res;
        return res;
    }

    // ------------------------------------------------------------ Lesen

    FlowDocument Read(WordprocessingDocument doc)
    {
        _main = doc.MainDocumentPart ?? throw new InvalidDataException("Die Datei enthält kein Word-Dokument.");

        try
        {
            var fs = _main.ThemePart?.Theme?.ThemeElements?.FontScheme;
            if (fs?.MinorFont?.LatinFont?.Typeface?.Value is { Length: > 0 } mi) _minorFont = mi;
            if (fs?.MajorFont?.LatinFont?.Typeface?.Value is { Length: > 0 } ma) _majorFont = ma;
        }
        catch { }

        var styles = _main.StyleDefinitionsPart?.Styles;
        if (styles != null)
        {
            var dd = styles.DocDefaults;
            _defRun = ReadRun(dd?.RunPropertiesDefault?.RunPropertiesBaseStyle);
            _defPara = ReadParaEl(dd?.ParagraphPropertiesDefault?.ParagraphPropertiesBaseStyle);
            foreach (var st in styles.Elements<W.Style>())
            {
                var id = st.StyleId?.Value;
                if (id == null) continue;
                var type = st.Type?.InnerText ?? "paragraph";
                _styles[id] = (ReadRun(st.StyleRunProperties), ReadParaEl(st.StyleParagraphProperties), st.BasedOn?.Val?.Value, st.StyleName?.Val?.Value, type);
                if (type == "paragraph" && st.Default?.Value == true) _defaultParaStyle = id;
            }
        }
        _defRun.Font ??= _minorFont;
        _defRun.SizePt ??= 10;

        var body = _main.Document?.Body;
        var fd = new FlowDocument { TextAlignment = TextAlignment.Left };
        var normal = _defRun.Over(Style(_defaultParaStyle).run);
        fd.FontFamily = new FontFamily(normal.Font ?? "Calibri");
        fd.FontSize = Units.PtToDip(normal.SizePt ?? 11);

        var sect = body?.Elements<W.SectionProperties>().LastOrDefault();
        ReadSection(sect);

        if (body != null) ReadBlocks(body.ChildElements, fd.Blocks);
        if (fd.Blocks.Count == 0) fd.Blocks.Add(new WpfParagraph());

        if (body != null)
        {
            if (body.Descendants<W.FootnoteReference>().Any() || body.Descendants<W.EndnoteReference>().Any()) Unsupported.Add("Fußnoten");
            if (body.Descendants<W.CommentReference>().Any()) Unsupported.Add("Kommentare");
            if (body.Descendants<W.InsertedRun>().Any() || body.Descendants<W.DeletedRun>().Any() || body.Descendants<W.MoveToRun>().Any()) Unsupported.Add("Änderungsverfolgung");
            if (body.Descendants<W.SectionProperties>().Count() > 1) Unsupported.Add("mehrere Abschnitte");
        }
        return fd;
    }

    void ReadSection(W.SectionProperties? sect)
    {
        if (sect == null) return;
        var sz = sect.GetFirstChild<W.PageSize>();
        if (sz?.Width?.Value is { } w && sz.Height?.Value is { } h && w > 1000 && h > 1000)
        {
            Page.Width = Units.TwipToDip(w);
            Page.Height = Units.TwipToDip(h);
        }
        var m = sect.GetFirstChild<W.PageMargin>();
        if (m != null)
        {
            if (m.Left?.Value is { } l) Page.Left = Units.TwipToDip(l);
            if (m.Right?.Value is { } r) Page.Right = Units.TwipToDip(r);
            if (m.Top?.Value is { } t) Page.Top = Units.TwipToDip(Math.Abs(t));
            if (m.Bottom?.Value is { } b) Page.Bottom = Units.TwipToDip(Math.Abs(b));
        }
    }

    sealed class ListState { public WpfList List = null!; public int NumId; }
    readonly List<ListState> _lists = new();

    void ReadBlocks(IEnumerable<OpenXmlElement> elements, BlockCollection target)
    {
        _lists.Clear();
        foreach (var el in elements)
        {
            switch (el)
            {
                case W.Paragraph p:
                    foreach (var b in ReadParagraph(p, target)) { }
                    break;
                case W.Table t:
                    _lists.Clear();
                    target.Add(ReadTable(t));
                    break;
                case W.SdtBlock sdt when sdt.SdtContentBlock != null:
                    ReadBlocksKeepLists(sdt.SdtContentBlock.ChildElements, target);
                    break;
                case W.CustomXmlBlock cx:
                    ReadBlocksKeepLists(cx.ChildElements, target);
                    break;
            }
        }
        _lists.Clear();
    }

    void ReadBlocksKeepLists(IEnumerable<OpenXmlElement> elements, BlockCollection target)
    {
        foreach (var el in elements)
        {
            if (el is W.Paragraph p) foreach (var _ in ReadParagraph(p, target)) { }
            else if (el is W.Table t) { _lists.Clear(); target.Add(ReadTable(t)); }
            else if (el is W.SdtBlock { SdtContentBlock: not null } sdt) ReadBlocksKeepLists(sdt.SdtContentBlock.ChildElements, target);
            else if (el is W.CustomXmlBlock cx) ReadBlocksKeepLists(cx.ChildElements, target);
        }
    }

    /// <summary>Liest einen Absatz; fügt ihn (ggf. als Listeneintrag) in target ein. Liefert zusätzliche Blöcke (Textfelder).</summary>
    IEnumerable<Block> ReadParagraph(W.Paragraph p, BlockCollection target)
    {
        var pPr = p.ParagraphProperties;
        var styleId = pPr?.ParagraphStyleId?.Val?.Value ?? _defaultParaStyle;
        var st = Style(styleId);
        var pf = _defPara.Over(st.para).Over(ReadPara(pPr));
        var markRun = _defRun.Over(st.run).Over(ReadRun(pPr?.ParagraphMarkRunProperties));
        var baseRun = _defRun.Over(st.run);

        var para = new WpfParagraph();
        ApplyParagraph(para, pf, markRun, styleId);
        if (_pendingPageBreak) { para.BreakPageBefore = true; _pendingPageBreak = false; }

        var extra = new List<Block>();
        var current = para;
        var parts = new List<WpfParagraph> { para };
        var inField = false;
        ReadInlines(p.ChildElements, () => current, baseRun, extra, ref inField, () =>
        {
            // Seitenumbruch mitten im Absatz: Rest in neuen Absatz
            var np = new WpfParagraph { BreakPageBefore = true };
            ApplyParagraph(np, pf, markRun, styleId);
            np.BreakPageBefore = true;
            parts.Add(np);
            current = np;
        });

        // Abschnittswechsel im Absatz → nächster Absatz auf neuer Seite
        if (pPr?.GetFirstChild<W.SectionProperties>() is { } sp)
        {
            var type = sp.GetFirstChild<W.SectionType>()?.Val?.InnerText;
            if (type == null || type is "nextPage" or "oddPage" or "evenPage") _pendingPageBreak = true;
        }

        // Leerer Absatz nach einem Seitenumbruch am Absatzende: Umbruch auf den nächsten verschieben
        if (parts.Count > 1 && parts[^1].Inlines.Count == 0 && p.NextSibling() != null)
        {
            parts.RemoveAt(parts.Count - 1);
            _pendingPageBreak = true;
        }

        var isList = pf.NumId is > 0;
        foreach (var part in parts)
        {
            if (isList && part == parts[0]) AddToList(part, pf.NumId!.Value, pf.Ilvl ?? 0, target);
            else
            {
                if (!isList) _lists.Clear();
                target.Add(part);
            }
        }
        foreach (var b in extra) { _lists.Clear(); target.Add(b); }
        return extra;
    }

    void ApplyParagraph(WpfParagraph para, PFmt pf, Fmt mark, string? styleId)
    {
        para.Margin = new Thickness(
            pf.NumId is > 0 ? 0 : Units.TwipToDip(pf.Left ?? 0), Units.TwipToDip(pf.Before ?? 0),
            Math.Max(0, Units.TwipToDip(pf.Right ?? 0)), Units.TwipToDip(pf.After ?? 0));
        if (pf.FirstLine is { } fl && pf.NumId is not > 0)
        {
            try { para.TextIndent = Units.TwipToDip(fl); } catch { }
        }
        para.TextAlignment = pf.Align switch
        {
            "center" => TextAlignment.Center,
            "right" or "end" => TextAlignment.Right,
            "both" or "distribute" => TextAlignment.Justify,
            _ => TextAlignment.Left
        };
        if (pf.PageBreak == true) para.BreakPageBefore = true;

        var sizeDip = Units.PtToDip(mark.SizePt ?? 11);
        para.FontSize = sizeDip;
        if (mark.Font != null) para.FontFamily = new FontFamily(mark.Font);

        double? lineAuto = null;
        if (pf.Line is { } line)
        {
            if (pf.LineRule is "exact" or "atLeast")
            {
                para.LineHeight = Math.Max(1, Units.TwipToDip(line));
                para.LineStackingStrategy = pf.LineRule == "exact" ? LineStackingStrategy.BlockLineHeight : LineStackingStrategy.MaxHeight;
            }
            else
            {
                lineAuto = line / 240.0;
                if (lineAuto >= 1.3)
                {
                    para.LineHeight = sizeDip * 1.17 * lineAuto.Value;
                    para.LineStackingStrategy = LineStackingStrategy.BlockLineHeight;
                }
            }
        }
        para.Tag = new ParaTag(StyleKey(styleId), lineAuto);
    }

    /// <summary>Bekannte Vorlagen über den (immer englischen) Namen erkennen, z. B. „heading 1“ → Heading1.</summary>
    string? StyleKey(string? id)
    {
        if (id == null || id == _defaultParaStyle) return null;
        var name = _styles.TryGetValue(id, out var s) ? s.name?.ToLowerInvariant() : null;
        return name switch
        {
            "title" => "Title",
            "heading 1" => "Heading1",
            "heading 2" => "Heading2",
            "heading 3" => "Heading3",
            _ => "raw:" + id
        };
    }

    void AddToList(WpfParagraph para, int numId, int level, BlockCollection target)
    {
        level = Math.Clamp(level, 0, 8);
        // Oberste Ebene: neue Liste, wenn eine andere Nummerierung beginnt
        if (_lists.Count == 0 || (level == 0 && _lists[0].NumId != numId))
        {
            _lists.Clear();
            var l = NewList(numId, 0);
            target.Add(l);
            _lists.Add(new ListState { List = l, NumId = numId });
        }
        while (_lists.Count > level + 1) _lists.RemoveAt(_lists.Count - 1);
        // Gleiche Ebene, aber andere Nummerierung → neue Unterliste
        if (level > 0 && _lists.Count == level + 1 && _lists[level].NumId != numId) _lists.RemoveAt(level);
        while (_lists.Count < level + 1)
        {
            var top = _lists[^1].List;
            var li = top.ListItems.LastListItem ?? AddItem(top);
            var nl = NewList(numId, _lists.Count);
            li.Blocks.Add(nl);
            _lists.Add(new ListState { List = nl, NumId = numId });
        }
        _lists[^1].List.ListItems.Add(new ListItem(para));
    }

    static ListItem AddItem(WpfList l) { var li = new ListItem(); l.ListItems.Add(li); return li; }

    WpfList NewList(int numId, int level)
    {
        var (fmt, start) = NumberFormat(numId, level);
        return new WpfList
        {
            MarkerStyle = fmt switch
            {
                "decimal" or "decimalZero" => TextMarkerStyle.Decimal,
                "lowerLetter" => TextMarkerStyle.LowerLatin,
                "upperLetter" => TextMarkerStyle.UpperLatin,
                "lowerRoman" => TextMarkerStyle.LowerRoman,
                "upperRoman" => TextMarkerStyle.UpperRoman,
                "none" => TextMarkerStyle.None,
                _ => level % 3 == 1 ? TextMarkerStyle.Circle : level % 3 == 2 ? TextMarkerStyle.Square : TextMarkerStyle.Disc
            },
            StartIndex = Math.Max(1, start),
            Margin = new Thickness(0),
            Padding = new Thickness(24, 0, 0, 0),
            MarkerOffset = 8
        };
    }

    (string fmt, int start) NumberFormat(int numId, int level)
    {
        try
        {
            var numbering = _main.NumberingDefinitionsPart?.Numbering;
            var num = numbering?.Elements<W.NumberingInstance>().FirstOrDefault(n => n.NumberID?.Value == numId);
            var absId = num?.AbstractNumId?.Val?.Value;
            var abs = numbering?.Elements<W.AbstractNum>().FirstOrDefault(a => a.AbstractNumberId?.Value == absId);
            var lvl = abs?.Elements<W.Level>().FirstOrDefault(l => l.LevelIndex?.Value == level);
            var start = lvl?.StartNumberingValue?.Val?.Value ?? 1;
            var ov = num?.Elements<W.LevelOverride>().FirstOrDefault(o => o.LevelIndex?.Value == level)?.StartOverrideNumberingValue?.Val?.Value;
            return (lvl?.NumberingFormat?.Val?.InnerText ?? "bullet", ov ?? start);
        }
        catch { return ("bullet", 1); }
    }

    // ------------------------------------------------------------ Zeichen

    void ReadInlines(IEnumerable<OpenXmlElement> children, Func<WpfParagraph> para, Fmt baseRun, List<Block> extra, ref bool inField,
        Action pageBreak, WpfHyperlink? link = null)
    {
        foreach (var el in children)
        {
            switch (el)
            {
                case W.Run r:
                    ReadRunEl(r, para, baseRun, extra, ref inField, pageBreak, link);
                    break;
                case W.Hyperlink h:
                {
                    WpfHyperlink? hl = null;
                    try
                    {
                        if (h.Id?.Value is { } rid)
                        {
                            var rel = _main.HyperlinkRelationships.FirstOrDefault(x => x.Id == rid);
                            if (rel != null) hl = new WpfHyperlink { NavigateUri = rel.Uri };
                        }
                    }
                    catch { }
                    if (hl != null) para().Inlines.Add(hl);
                    ReadInlines(h.ChildElements, para, baseRun, extra, ref inField, pageBreak, hl ?? link);
                    break;
                }
                case W.SimpleField sf:
                    ReadInlines(sf.ChildElements, para, baseRun, extra, ref inField, pageBreak, link);
                    break;
                case W.InsertedRun ins:
                    ReadInlines(ins.ChildElements, para, baseRun, extra, ref inField, pageBreak, link);
                    break;
                case W.SdtRun sdt when sdt.SdtContentRun != null:
                    ReadInlines(sdt.SdtContentRun.ChildElements, para, baseRun, extra, ref inField, pageBreak, link);
                    break;
                case W.MoveToRun mv:   // verschobener Text (Änderungsverfolgung) – neue Stelle
                    ReadInlines(mv.ChildElements, para, baseRun, extra, ref inField, pageBreak, link);
                    break;
                case W.BidirectionalOverride or W.BidirectionalEmbedding:
                    ReadInlines(el.ChildElements, para, baseRun, extra, ref inField, pageBreak, link);
                    break;
                case OpenXmlUnknownElement { LocalName: "smartTag" } sm:
                    // Smarttags aus Word 2003–2007 umschließen normalen Text (Orte, Namen …)
                    ReadInlines(new W.Paragraph { InnerXml = sm.InnerXml }.ChildElements, para, baseRun, extra, ref inField, pageBreak, link);
                    break;
                case W.CustomXmlRun cxr:
                    ReadInlines(cxr.ChildElements, para, baseRun, extra, ref inField, pageBreak, link);
                    break;
                case DocumentFormat.OpenXml.Math.OfficeMath m:
                    Add(para, link, new WpfRun(m.InnerText), baseRun);
                    break;
                case DocumentFormat.OpenXml.Math.Paragraph mp:
                    Add(para, link, new WpfRun(mp.InnerText), baseRun);
                    break;
            }
        }
    }

    void Add(Func<WpfParagraph> para, WpfHyperlink? link, Inline inline, Fmt? fmt)
    {
        if (fmt != null) ApplyRun(inline, fmt);
        if (link != null && link.Parent != null) link.Inlines.Add(inline);
        else para().Inlines.Add(inline);
    }

    void ReadRunEl(W.Run r, Func<WpfParagraph> para, Fmt baseRun, List<Block> extra, ref bool inField, Action pageBreak, WpfHyperlink? link)
    {
        var rPr = r.RunProperties;
        var fmt = baseRun;
        if (rPr?.RunStyle?.Val?.Value is { } rs && _styles.ContainsKey(rs)) fmt = fmt.Over(Style(rs).run);
        fmt = fmt.Over(ReadRun(rPr));

        var sb = new System.Text.StringBuilder();
        void Flush()
        {
            if (sb.Length == 0) return;
            var text = fmt.Caps == true ? sb.ToString().ToUpper(CultureInfo.CurrentCulture) : sb.ToString();
            Add(para, link, new WpfRun(text), fmt);
            sb.Clear();
        }

        foreach (var c in r.ChildElements)
        {
            switch (c)
            {
                case W.FieldChar fc:
                    var t = fc.FieldCharType?.InnerText;
                    if (t == "begin") inField = true;
                    else if (t is "separate" or "end") inField = false;
                    break;
                case W.Text tx when !inField:
                    sb.Append(tx.Text);
                    break;
                case W.TabChar when !inField:
                    sb.Append('\t');
                    break;
                case W.NoBreakHyphen:
                    sb.Append('\u2011');
                    break;
                case W.SoftHyphen:
                    sb.Append('\u00ad');
                    break;
                case W.SymbolChar sym:
                    sb.Append(sym.Font?.Value?.Contains("Wingdings", StringComparison.OrdinalIgnoreCase) == true ? "•" : SymbolText(sym));
                    break;
                case W.Break br:
                    Flush();
                    if (br.Type?.InnerText == "page") pageBreak();
                    else Add(para, link, new LineBreak(), null);
                    break;
                case W.CarriageReturn:
                    Flush();
                    Add(para, link, new LineBreak(), null);
                    break;
                case W.Drawing d:
                    Flush();
                    ReadDrawing(d, para, link, extra);
                    break;
                case W.Picture pict:
                    Flush();
                    ReadVml(pict, para, link, extra);
                    break;
                case AlternateContent ac:
                    Flush();
                    ReadAlternate(ac, para, link, extra);
                    break;
            }
        }
        Flush();
    }

    static string SymbolText(W.SymbolChar sym)
    {
        try
        {
            var code = Convert.ToInt32(sym.Char?.Value ?? "0", 16);
            if (code >= 0xF000) code -= 0xF000;
            return code > 31 ? ((char)code).ToString() : "";
        }
        catch { return ""; }
    }

    void ReadAlternate(AlternateContent ac, Func<WpfParagraph> para, WpfHyperlink? link, List<Block> extra)
    {
        var choice = ac.GetFirstChild<AlternateContentChoice>();
        var fallback = ac.GetFirstChild<AlternateContentFallback>();
        var src = (OpenXmlElement?)choice ?? fallback;
        if (src == null) return;
        var boxes = src.Descendants<W.TextBoxContent>().ToList();
        if (boxes.Count == 0 && fallback != null) boxes = fallback.Descendants<W.TextBoxContent>().ToList();
        if (boxes.Count > 0) { foreach (var b in boxes) ReadTextBox(b, extra); return; }
        var drawing = src.Descendants<W.Drawing>().FirstOrDefault() ?? fallback?.Descendants<W.Drawing>().FirstOrDefault();
        if (drawing != null) ReadDrawing(drawing, para, link, extra);
        else if (src.Descendants<A.Blip>().Any()) ReadBlipIn(src, para, link);
        else Note("Formen/Grafiken");
    }

    void ReadTextBox(W.TextBoxContent box, List<Block> extra)
    {
        Note("Textfelder (werden als normaler Text angezeigt)");
        var fake = new FlowDocument();
        var saved = new List<ListState>(_lists);
        ReadBlocksKeepLists(box.ChildElements, fake.Blocks);
        _lists.Clear(); _lists.AddRange(saved);
        extra.AddRange(fake.Blocks.ToList());
        fake.Blocks.Clear();
    }

    void ReadVml(W.Picture pict, Func<WpfParagraph> para, WpfHyperlink? link, List<Block> extra)
    {
        var boxes = pict.Descendants<W.TextBoxContent>().ToList();
        if (boxes.Count > 0) { foreach (var b in boxes) ReadTextBox(b, extra); return; }
        // <v:imagedata r:id="…"/>
        foreach (var e in pict.Descendants())
        {
            if (e.LocalName != "imagedata") continue;
            var id = e.GetAttributes().FirstOrDefault(a => a.LocalName == "id" && a.NamespaceUri.Contains("relationships")).Value;
            if (id != null) { AddImage(id, null, null, para, link); return; }
        }
    }

    void ReadDrawing(W.Drawing d, Func<WpfParagraph> para, WpfHyperlink? link, List<Block> extra)
    {
        var boxes = d.Descendants<W.TextBoxContent>().ToList();
        if (boxes.Count > 0) { foreach (var b in boxes) ReadTextBox(b, extra); return; }
        ReadBlipIn(d, para, link);
    }

    void ReadBlipIn(OpenXmlElement d, Func<WpfParagraph> para, WpfHyperlink? link)
    {
        var blip = d.Descendants<A.Blip>().FirstOrDefault();
        if (blip?.Embed?.Value is not { } id) { Note("Formen/Grafiken"); return; }
        var ext = d.Descendants<DW.Extent>().FirstOrDefault();
        double? w = ext?.Cx?.Value is { } cx ? cx / 9525.0 : null;
        double? h = ext?.Cy?.Value is { } cy ? cy / 9525.0 : null;
        AddImage(id, w, h, para, link);
    }

    void AddImage(string relId, double? w, double? h, Func<WpfParagraph> para, WpfHyperlink? link)
    {
        try
        {
            if (_main.GetPartById(relId) is not ImagePart part) return;
            byte[] bytes;
            using (var s = part.GetStream()) { using var ms = new MemoryStream(); s.CopyTo(ms); bytes = ms.ToArray(); }
            var img = ImageHelper.Create(bytes, w, h);
            if (img == null) { Note("Bilder in diesem Format"); return; }
            Add(para, link, new InlineUIContainer(img) { BaselineAlignment = BaselineAlignment.Bottom }, null);
        }
        catch { Note("Bilder"); }
    }

    void Note(string what) { if (!Unsupported.Contains(what)) Unsupported.Add(what); }

    void ApplyRun(TextElement el, Fmt f)
    {
        if (f.Bold == true) el.FontWeight = FontWeights.Bold;
        if (f.Italic == true) el.FontStyle = FontStyles.Italic;
        if (f.SizePt is { } sz) el.FontSize = Units.PtToDip(sz);
        if (f.Font != null) el.FontFamily = new FontFamily(f.Font);
        if (f.Color != null && f.Color != "000000" && TryColor(f.Color, out var c)) el.Foreground = new SolidColorBrush(c);
        if (f.Back != null && TryColor(f.Back, out var b)) el.Background = new SolidColorBrush(b);
        if (el is Inline inl)
        {
            var deco = new TextDecorationCollection();
            if (f.Underline == true) deco.Add(TextDecorations.Underline);
            if (f.Strike == true) deco.Add(TextDecorations.Strikethrough);
            if (deco.Count > 0) inl.TextDecorations = deco;
            if (f.VertAlign == "superscript") { Typography.SetVariants(inl, FontVariants.Superscript); inl.BaselineAlignment = BaselineAlignment.Superscript; }
            else if (f.VertAlign == "subscript") { Typography.SetVariants(inl, FontVariants.Subscript); inl.BaselineAlignment = BaselineAlignment.Subscript; }
        }
    }

    public static bool TryColor(string hex, out Color c)
    {
        c = Colors.Black;
        if (hex.Length != 6) return false;
        try { c = (Color)ColorConverter.ConvertFromString("#" + hex); return true; }
        catch { return false; }
    }

    // ------------------------------------------------------------ Tabellen

    WpfTable ReadTable(W.Table t)
    {
        var table = new WpfTable { CellSpacing = 0, Margin = new Thickness(0, 0, 0, 8) };
        var grid = t.GetFirstChild<W.TableGrid>()?.Elements<W.GridColumn>().Select(g => Num(g.Width?.Value) ?? 1440).ToList() ?? new List<double>();
        var tblPr = t.GetFirstChild<W.TableProperties>();
        var styleId = tblPr?.TableStyle?.Val?.Value ?? "";
        var borders = tblPr?.TableBorders;
        bool HasLine(OpenXmlElement? b) => b is W.BorderType bt && bt.Val != null && bt.Val.InnerText is not ("nil" or "none");
        var lines = borders != null
            ? HasLine(borders.InsideHorizontalBorder) || HasLine(borders.TopBorder) || HasLine(borders.InsideVerticalBorder)
            : styleId.Contains("Grid", StringComparison.OrdinalIgnoreCase) || styleId.Contains("Gitter", StringComparison.OrdinalIgnoreCase) ||
              (_styles.TryGetValue(styleId, out var ts) && ts.name?.Contains("grid", StringComparison.OrdinalIgnoreCase) == true);

        foreach (var g in grid) table.Columns.Add(new TableColumn { Width = new GridLength(Math.Max(10, Units.TwipToDip(g))) });
        if (lines) table.BorderBrush = Brushes.Black;
        if (lines) table.BorderThickness = new Thickness(0.75, 0.75, 0, 0);

        var rowGroup = new TableRowGroup();
        table.RowGroups.Add(rowGroup);

        // Zeilen mit Rasterposition jeder Zelle, um vertikal verbundene Zellen zu erkennen
        var rows = t.Elements<W.TableRow>().ToList();
        var layout = rows.Select(tr =>
        {
            var list = new List<(int col, int span, W.TableCell cell)>();
            var col = tr.TableRowProperties?.GetFirstChild<W.GridBefore>()?.Val?.Value ?? 0;
            foreach (var tc in tr.Elements<W.TableCell>())
            {
                var span = tc.TableCellProperties?.GridSpan?.Val?.Value ?? 1;
                list.Add((col, span, tc));
                col += span;
            }
            return list;
        }).ToList();

        for (var i = 0; i < rows.Count; i++)
        {
            var row = new WpfTableRow();
            foreach (var (col, span, tc) in layout[i])
            {
                var vm = tc.TableCellProperties?.VerticalMerge;
                if (vm != null && (vm.Val == null || vm.Val.InnerText == "continue")) continue;
                var rowSpan = 1;
                if (vm != null)
                    for (var k = i + 1; k < rows.Count; k++)
                    {
                        var below = layout[k].FirstOrDefault(x => x.col == col);
                        var bvm = below.cell?.TableCellProperties?.VerticalMerge;
                        if (below.cell == null || bvm == null || (bvm.Val != null && bvm.Val.InnerText != "continue")) break;
                        rowSpan++;
                    }
                var cell = new WpfTableCell
                {
                    ColumnSpan = Math.Max(1, span), RowSpan = rowSpan, Padding = new Thickness(5, 2, 5, 2),
                    BorderBrush = Brushes.Black, BorderThickness = lines ? new Thickness(0, 0, 0.75, 0.75) : new Thickness(0)
                };
                var fill = tc.TableCellProperties?.Shading?.Fill?.Value;
                if (fill != null && TryColor(fill, out var fc)) cell.Background = new SolidColorBrush(fc);
                var saved = new List<ListState>(_lists);
                _lists.Clear();
                ReadBlocksKeepLists(tc.ChildElements, cell.Blocks);
                _lists.Clear(); _lists.AddRange(saved);
                if (cell.Blocks.Count == 0) cell.Blocks.Add(new WpfParagraph());
                foreach (var b in cell.Blocks.OfType<WpfParagraph>()) b.Margin = new Thickness(b.Margin.Left, b.Margin.Top, b.Margin.Right, Math.Min(b.Margin.Bottom, 4));
                row.Cells.Add(cell);
            }
            rowGroup.Rows.Add(row);
        }
        return table;
    }
}

public static class ImageHelper
{
    public static Image? Create(byte[] bytes, double? width, double? height)
    {
        try
        {
            var bmp = new BitmapImage();
            bmp.BeginInit();
            bmp.CacheOption = BitmapCacheOption.OnLoad;
            bmp.StreamSource = new MemoryStream(bytes);
            bmp.EndInit();
            bmp.Freeze();
            var w = width ?? bmp.Width;
            var h = height ?? bmp.Height;
            return new Image { Source = bmp, Width = w, Height = h, Stretch = Stretch.Fill, Tag = new ImageData(bytes) };
        }
        catch { return null; }
    }

    /// <summary>Bild als Bytes (Original oder als PNG neu kodiert) plus Dateityp.</summary>
    public static (byte[] bytes, string type) Bytes(Image img)
    {
        if (img.Tag is ImageData d)
        {
            var t = Detect(d.Bytes);
            if (t != null) return (d.Bytes, t);
        }
        var enc = new PngBitmapEncoder();
        enc.Frames.Add(BitmapFrame.Create((BitmapSource)img.Source));
        using var ms = new MemoryStream();
        enc.Save(ms);
        return (ms.ToArray(), "png");
    }

    static string? Detect(byte[] b)
    {
        if (b.Length < 4) return null;
        if (b[0] == 0x89 && b[1] == 0x50) return "png";
        if (b[0] == 0xFF && b[1] == 0xD8) return "jpeg";
        if (b[0] == 0x47 && b[1] == 0x49) return "gif";
        if (b[0] == 0x42 && b[1] == 0x4D) return "bmp";
        return null;
    }
}
