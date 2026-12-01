using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using W = DocumentFormat.OpenXml.Wordprocessing;
using WpfParagraph = System.Windows.Documents.Paragraph;
using WpfRun = System.Windows.Documents.Run;
using WpfTable = System.Windows.Documents.Table;
using WpfList = System.Windows.Documents.List;
using WpfHyperlink = System.Windows.Documents.Hyperlink;

namespace WomOffice.Text;

/// <summary>
/// Schreibt ein FlowDocument als .docx. Wurde das Dokument aus einer .docx geöffnet, bleiben deren
/// Kopf-/Fußzeilen, Formatvorlagen und Einstellungen erhalten – nur der Textkörper wird ersetzt.
/// </summary>
public class DocxWriter
{
    MainDocumentPart _main = null!;
    W.Numbering? _numbering;
    readonly Dictionary<string, int> _abstractByFormat = new();
    int _nextAbstract = 1, _nextNum = 1;
    uint _docPrId = 1000;
    readonly Dictionary<string, string?> _styleIds = new();
    int _textWidthTwips = 9000;

    public static void Save(FlowDocument doc, PageSetup page, string path, string? sourceDocx)
    {
        var tmp = path + ".wom-tmp";
        try
        {
            var preserve = sourceDocx != null && File.Exists(sourceDocx) &&
                           Path.GetExtension(sourceDocx).Equals(".docx", StringComparison.OrdinalIgnoreCase);
            if (preserve)
            {
                File.Copy(sourceDocx!, tmp, true);
                File.SetAttributes(tmp, FileAttributes.Normal);
                try
                {
                    using var wd = WordprocessingDocument.Open(tmp, true);
                    new DocxWriter().Write(wd, doc, page, false);
                }
                catch (OpenXmlPackageException) { preserve = false; }
            }
            if (!preserve)
            {
                using var wd = WordprocessingDocument.Create(tmp, WordprocessingDocumentType.Document);
                new DocxWriter().Write(wd, doc, page, true);
            }
            File.Move(tmp, path, true);
        }
        finally
        {
            try { if (File.Exists(tmp)) File.Delete(tmp); } catch { }
        }
    }

    void Write(WordprocessingDocument wd, FlowDocument doc, PageSetup page, bool fresh)
    {
        _main = wd.MainDocumentPart ?? wd.AddMainDocumentPart();
        if (fresh || _main.Document == null) InitParts(doc);
        _main.Document ??= new W.Document(new W.Body());
        var body = _main.Document.Body ??= new W.Body();

        _textWidthTwips = Units.DipToTwip(page.Width - page.Left - page.Right);
        PrepareNumbering();

        var sect = (W.SectionProperties?)body.Elements<W.SectionProperties>().LastOrDefault()?.CloneNode(true) ?? new W.SectionProperties();
        body.RemoveAllChildren();

        var blocks = doc.Blocks.ToList();
        foreach (var b in blocks) WriteBlock(b, body, null, 0);
        if (!body.HasChildren || body.LastChild is W.Table) body.Append(new W.Paragraph());

        // Seitenformat
        var pgSz = sect.GetFirstChild<W.PageSize>();
        if (pgSz == null) { pgSz = new W.PageSize(); sect.AddChild(pgSz); }
        pgSz.Width = (UInt32Value)(uint)Units.DipToTwip(page.Width);
        pgSz.Height = (UInt32Value)(uint)Units.DipToTwip(page.Height);
        if (page.Width > page.Height) pgSz.Orient = W.PageOrientationValues.Landscape; else pgSz.Orient = null;
        var pgMar = sect.GetFirstChild<W.PageMargin>();
        if (pgMar == null)
        {
            pgMar = new W.PageMargin { Header = 708, Footer = 708, Gutter = 0 };
            sect.AddChild(pgMar);
        }
        pgMar.Top = Units.DipToTwip(page.Top);
        pgMar.Bottom = Units.DipToTwip(page.Bottom);
        pgMar.Left = (UInt32Value)(uint)Units.DipToTwip(page.Left);
        pgMar.Right = (UInt32Value)(uint)Units.DipToTwip(page.Right);
        body.Append(sect);
        _main.Document.Save();
    }

    // ------------------------------------------------------------ Neues Dokument

    void InitParts(FlowDocument doc)
    {
        _main.Document = new W.Document(new W.Body());
        var font = FirstFont(doc.FontFamily) ?? "Calibri";
        var size = HalfPoints(doc.FontSize);

        var stylesPart = _main.StyleDefinitionsPart ?? _main.AddNewPart<StyleDefinitionsPart>();
        stylesPart.Styles = new W.Styles(
            new W.DocDefaults(
                new W.RunPropertiesDefault(new W.RunPropertiesBaseStyle(
                    new W.RunFonts { Ascii = font, HighAnsi = font, ComplexScript = font, EastAsia = font },
                    new W.FontSize { Val = size.ToString(CultureInfo.InvariantCulture) },
                    new W.FontSizeComplexScript { Val = size.ToString(CultureInfo.InvariantCulture) },
                    new W.Languages { Val = "de-DE", EastAsia = "en-US", Bidi = "ar-SA" })),
                new W.ParagraphPropertiesDefault(new W.ParagraphPropertiesBaseStyle(
                    new W.SpacingBetweenLines { After = "160", Line = "259", LineRule = W.LineSpacingRuleValues.Auto }))),
            new W.Style(new W.StyleName { Val = "Normal" }, new W.PrimaryStyle()) { Type = W.StyleValues.Paragraph, StyleId = "Normal", Default = true },
            Heading("Title", "Title", 52, false, "0E2546", 0),
            Heading("Heading1", "heading 1", 32, true, "1F3864", 240),
            Heading("Heading2", "heading 2", 26, true, "1F3864", 160),
            Heading("Heading3", "heading 3", 24, true, "1F3864", 120),
            new W.Style(new W.StyleName { Val = "Hyperlink" }, new W.StyleRunProperties(new W.Color { Val = "0563C1" }, new W.Underline { Val = W.UnderlineValues.Single }))
            { Type = W.StyleValues.Character, StyleId = "Hyperlink" });
        stylesPart.Styles.Save();

        var settings = _main.DocumentSettingsPart ?? _main.AddNewPart<DocumentSettingsPart>();
        settings.Settings = new W.Settings(
            new W.DefaultTabStop { Val = 708 },
            new W.Compatibility(new W.CompatibilitySetting
            {
                Name = W.CompatSettingNameValues.CompatibilityMode, Uri = "http://schemas.microsoft.com/office/word", Val = "15"
            }));
        settings.Settings.Save();
    }

    static W.Style Heading(string id, string name, int halfPoints, bool bold, string color, int before)
    {
        var rPr = new W.StyleRunProperties();
        if (bold) rPr.Append(new W.Bold());
        rPr.Append(new W.Color { Val = color });
        rPr.Append(new W.FontSize { Val = halfPoints.ToString(CultureInfo.InvariantCulture) });
        return new W.Style(
            new W.StyleName { Val = name },
            new W.BasedOn { Val = "Normal" },
            new W.NextParagraphStyle { Val = "Normal" },
            new W.PrimaryStyle(),
            new W.StyleParagraphProperties(new W.KeepNext(), new W.SpacingBetweenLines { Before = before.ToString(CultureInfo.InvariantCulture), After = "80" }),
            rPr)
        { Type = W.StyleValues.Paragraph, StyleId = id };
    }

    /// <summary>Formatvorlage im Dokument finden (bei deutschem Word z. B. „berschrift1“) oder ergänzen.</summary>
    string? StyleId(string? key)
    {
        if (key == null) return null;
        if (_styleIds.TryGetValue(key, out var cached)) return cached;
        var styles = _main.StyleDefinitionsPart?.Styles;
        string? id = null;
        if (key.StartsWith("raw:"))
        {
            var raw = key[4..];
            id = styles?.Elements<W.Style>().Any(s => s.StyleId?.Value == raw) == true ? raw : null;
        }
        else
        {
            var name = key switch { "Title" => "title", "Heading1" => "heading 1", "Heading2" => "heading 2", "Heading3" => "heading 3", _ => key };
            id = styles?.Elements<W.Style>().FirstOrDefault(s => string.Equals(s.StyleName?.Val?.Value, name, StringComparison.OrdinalIgnoreCase))?.StyleId?.Value;
            if (id == null && styles != null && !styles.Elements<W.Style>().Any(s => s.StyleId?.Value == key))
            {
                styles.Append(key switch
                {
                    "Title" => Heading("Title", "Title", 52, false, "0E2546", 0),
                    "Heading1" => Heading("Heading1", "heading 1", 32, true, "1F3864", 240),
                    "Heading2" => Heading("Heading2", "heading 2", 26, true, "1F3864", 160),
                    _ => Heading("Heading3", "heading 3", 24, true, "1F3864", 120)
                });
                id = key;
            }
        }
        _styleIds[key] = id;
        return id;
    }

    // ------------------------------------------------------------ Aufzählungen

    void PrepareNumbering()
    {
        var part = _main.NumberingDefinitionsPart;
        if (part == null)
        {
            part = _main.AddNewPart<NumberingDefinitionsPart>();
            part.Numbering = new W.Numbering();
        }
        _numbering = part.Numbering ??= new W.Numbering();
        _nextAbstract = _numbering.Elements<W.AbstractNum>().Select(a => a.AbstractNumberId?.Value ?? 0).DefaultIfEmpty(0).Max() + 1;
        _nextNum = _numbering.Elements<W.NumberingInstance>().Select(n => n.NumberID?.Value ?? 0).DefaultIfEmpty(0).Max() + 1;
    }

    static string FormatName(TextMarkerStyle m) => m switch
    {
        TextMarkerStyle.Decimal => "decimal",
        TextMarkerStyle.LowerLatin => "lowerLetter",
        TextMarkerStyle.UpperLatin => "upperLetter",
        TextMarkerStyle.LowerRoman => "lowerRoman",
        TextMarkerStyle.UpperRoman => "upperRoman",
        TextMarkerStyle.None => "none",
        _ => "bullet"
    };

    int AbstractFor(string fmt)
    {
        if (_abstractByFormat.TryGetValue(fmt, out var id)) return id;
        id = _nextAbstract++;
        var abs = new W.AbstractNum { AbstractNumberId = id };
        abs.Append(new W.MultiLevelType { Val = W.MultiLevelValues.HybridMultilevel });
        string[] bullets = { "•", "o", "▪" };
        for (var i = 0; i < 9; i++)
        {
            var lvl = new W.Level { LevelIndex = i };
            lvl.Append(new W.StartNumberingValue { Val = 1 });
            lvl.Append(new W.NumberingFormat { Val = new EnumValue<W.NumberFormatValues>(new W.NumberFormatValues(fmt)) });
            var text = fmt switch
            {
                "bullet" => bullets[i % 3],
                "none" => "",
                "lowerLetter" or "upperLetter" => $"%{i + 1})",
                _ => $"%{i + 1}."
            };
            lvl.Append(new W.LevelText { Val = text });
            lvl.Append(new W.LevelJustification { Val = W.LevelJustificationValues.Left });
            lvl.Append(new W.PreviousParagraphProperties(new W.Indentation { Left = (720 * (i + 1)).ToString(CultureInfo.InvariantCulture), Hanging = "360" }));
            if (fmt == "bullet")
                lvl.Append(new W.NumberingSymbolRunProperties(new W.RunFonts { Ascii = i % 3 == 1 ? "Courier New" : "Calibri", HighAnsi = i % 3 == 1 ? "Courier New" : "Calibri", Hint = W.FontTypeHintValues.Default }));
            abs.Append(lvl);
        }
        var firstNum = _numbering!.GetFirstChild<W.NumberingInstance>();
        if (firstNum != null) _numbering.InsertBefore(abs, firstNum);
        else
        {
            var lastAbs = _numbering.Elements<W.AbstractNum>().LastOrDefault();
            if (lastAbs != null) lastAbs.InsertAfterSelf(abs); else _numbering.PrependChild(abs);
        }
        _abstractByFormat[fmt] = id;
        return id;
    }

    int NewNum(WpfList list, int level)
    {
        var fmt = FormatName(list.MarkerStyle);
        var abs = AbstractFor(fmt);
        var id = _nextNum++;
        var num = new W.NumberingInstance(new W.AbstractNumId { Val = abs }) { NumberID = id };
        if (fmt != "bullet" && fmt != "none")
            num.Append(new W.LevelOverride(new W.StartOverrideNumberingValue { Val = Math.Max(1, list.StartIndex) }) { LevelIndex = level });
        _numbering!.Append(num);
        return id;
    }

    // ------------------------------------------------------------ Blöcke

    void WriteBlock(Block b, OpenXmlCompositeElement target, (int numId, int level)? num, int listDepth)
    {
        switch (b)
        {
            case WpfParagraph p:
                target.Append(WriteParagraph(p, num, 0));
                break;
            case WpfList l:
                WriteList(l, target, listDepth);
                break;
            case WpfTable t:
                if (target.LastChild is W.Table) target.Append(new W.Paragraph());
                target.Append(WriteTable(t));
                break;
            case Section s:
                foreach (var c in s.Blocks.ToList()) WriteBlock(c, target, null, listDepth);
                break;
            case BlockUIContainer bc when bc.Child is Image img:
                var para = new W.Paragraph();
                para.Append(ImageRun(img));
                target.Append(para);
                break;
        }
    }

    void WriteList(WpfList l, OpenXmlCompositeElement target, int depth)
    {
        var level = Math.Min(depth, 8);
        var numId = NewNum(l, level);
        foreach (var item in l.ListItems.ToList())
        {
            var first = true;
            foreach (var b in item.Blocks.ToList())
            {
                if (b is WpfParagraph p)
                {
                    target.Append(WriteParagraph(p, first ? (numId, level) : null, first ? 0 : 720 * (level + 1)));
                    first = false;
                }
                else if (b is WpfList nested) WriteList(nested, target, depth + 1);
                else WriteBlock(b, target, null, depth);
            }
            if (first) target.Append(WriteParagraph(new WpfParagraph(), (numId, level), 0));
        }
    }

    W.Paragraph WriteParagraph(WpfParagraph p, (int numId, int level)? num, int extraIndentTwips)
    {
        var para = new W.Paragraph();
        var pPr = new W.ParagraphProperties();
        var tag = p.Tag as ParaTag;
        if (StyleId(tag?.Style) is { } sid) pPr.ParagraphStyleId = new W.ParagraphStyleId { Val = sid };
        if (p.BreakPageBefore) pPr.PageBreakBefore = new W.PageBreakBefore();
        if (num is { } n)
            pPr.NumberingProperties = new W.NumberingProperties(new W.NumberingLevelReference { Val = n.level }, new W.NumberingId { Val = n.numId });

        var sp = new W.SpacingBetweenLines
        {
            Before = Units.DipToTwip(Clean(p.Margin.Top)).ToString(CultureInfo.InvariantCulture),
            After = Units.DipToTwip(Clean(p.Margin.Bottom)).ToString(CultureInfo.InvariantCulture)
        };
        if (tag?.LineAuto is { } la && (double.IsNaN(p.LineHeight) || Math.Abs(p.LineHeight - p.FontSize * 1.17 * la) < 0.5))
        {
            sp.Line = ((int)Math.Round(la * 240)).ToString(CultureInfo.InvariantCulture);
            sp.LineRule = W.LineSpacingRuleValues.Auto;
        }
        else if (!double.IsNaN(p.LineHeight) && p.LineHeight > 0)
        {
            sp.Line = Units.DipToTwip(p.LineHeight).ToString(CultureInfo.InvariantCulture);
            sp.LineRule = p.LineStackingStrategy == LineStackingStrategy.BlockLineHeight ? W.LineSpacingRuleValues.Exact : W.LineSpacingRuleValues.AtLeast;
        }
        else if (tag?.LineAuto == null && tag?.Style == null)
        {
            sp.Line = "240";
            sp.LineRule = W.LineSpacingRuleValues.Auto;
        }
        pPr.SpacingBetweenLines = sp;

        var left = Units.DipToTwip(Clean(p.Margin.Left)) + extraIndentTwips;
        var right = Units.DipToTwip(Clean(p.Margin.Right));
        var indent = Units.DipToTwip(Clean(p.TextIndent, allowNegative: true));
        if (num == null && (left != 0 || right != 0 || indent != 0))
        {
            var ind = new W.Indentation();
            if (left != 0) ind.Left = left.ToString(CultureInfo.InvariantCulture);
            if (right != 0) ind.Right = right.ToString(CultureInfo.InvariantCulture);
            if (indent > 0) ind.FirstLine = indent.ToString(CultureInfo.InvariantCulture);
            else if (indent < 0) ind.Hanging = (-indent).ToString(CultureInfo.InvariantCulture);
            pPr.Indentation = ind;
        }

        pPr.Justification = new W.Justification
        {
            Val = p.TextAlignment switch
            {
                TextAlignment.Center => W.JustificationValues.Center,
                TextAlignment.Right => W.JustificationValues.Right,
                TextAlignment.Justify => W.JustificationValues.Both,
                _ => W.JustificationValues.Left
            }
        };
        // Schrift der Absatzmarke (wichtig für die Höhe leerer Zeilen)
        pPr.ParagraphMarkRunProperties = new W.ParagraphMarkRunProperties(
            new W.RunFonts { Ascii = FirstFont(p.FontFamily), HighAnsi = FirstFont(p.FontFamily), ComplexScript = FirstFont(p.FontFamily) },
            new W.FontSize { Val = HalfPoints(p.FontSize).ToString(CultureInfo.InvariantCulture) },
            new W.FontSizeComplexScript { Val = HalfPoints(p.FontSize).ToString(CultureInfo.InvariantCulture) });
        para.Append(pPr);

        foreach (var inline in p.Inlines.ToList()) WriteInline(inline, para);
        return para;
    }

    static double Clean(double v, bool allowNegative = false) => double.IsNaN(v) || double.IsInfinity(v) ? 0 : allowNegative ? v : Math.Max(0, v);

    void WriteInline(Inline inline, OpenXmlCompositeElement target)
    {
        switch (inline)
        {
            case WpfHyperlink h:
            {
                OpenXmlCompositeElement container = target;
                if (h.NavigateUri != null)
                {
                    try
                    {
                        var rel = _main.AddHyperlinkRelationship(h.NavigateUri, h.NavigateUri.IsAbsoluteUri);
                        var hl = new W.Hyperlink { Id = rel.Id, History = true };
                        target.Append(hl);
                        container = hl;
                    }
                    catch { }
                }
                foreach (var i in h.Inlines.ToList()) WriteInline(i, container);
                break;
            }
            case Span s:
                foreach (var i in s.Inlines.ToList()) WriteInline(i, target);
                break;
            case WpfRun r:
                WriteText(r, r.Text, target);
                break;
            case LineBreak lb:
                target.Append(new W.Run(RunProps(lb), new W.Break()));
                break;
            case InlineUIContainer ui when ui.Child is Image img:
                target.Append(ImageRun(img));
                break;
        }
    }

    void WriteText(TextElement el, string text, OpenXmlCompositeElement target)
    {
        if (string.IsNullOrEmpty(text)) return;
        var run = new W.Run(RunProps(el));
        var sb = new System.Text.StringBuilder();
        void Flush()
        {
            if (sb.Length == 0) return;
            run.Append(new W.Text(sb.ToString()) { Space = SpaceProcessingModeValues.Preserve });
            sb.Clear();
        }
        foreach (var ch in text)
        {
            if (ch == '\t') { Flush(); run.Append(new W.TabChar()); }
            else if (ch == '\n' || ch == '\v' || ch == '\u2028') { Flush(); run.Append(new W.Break()); }
            else if (ch == '\r') { }
            else if (ch == '\u2011') { Flush(); run.Append(new W.NoBreakHyphen()); }
            else if (ch < 0x20 && ch != '\t') { }
            else sb.Append(ch);
        }
        Flush();
        target.Append(run);
    }

    W.RunProperties RunProps(TextElement el)
    {
        var rPr = new W.RunProperties();
        var font = FirstFont(el.FontFamily);
        if (font != null) rPr.RunFonts = new W.RunFonts { Ascii = font, HighAnsi = font, ComplexScript = font, EastAsia = font };
        if (el.FontWeight >= FontWeights.SemiBold) rPr.Bold = new W.Bold();
        if (el.FontStyle == FontStyles.Italic || el.FontStyle == FontStyles.Oblique) rPr.Italic = new W.Italic();

        TextDecorationCollection? deco = (el as Inline)?.TextDecorations;
        // Unterstreichung kann auch von einem umgebenden Element stammen
        for (var parent = el.Parent as Inline; (deco == null || deco.Count == 0) && parent != null; parent = parent.Parent as Inline)
            deco = parent.TextDecorations;
        if (deco != null && deco.Any(d => d.Location == TextDecorationLocation.Strikethrough)) rPr.Strike = new W.Strike();

        if (el.Foreground is SolidColorBrush fg && fg.Color != Colors.Black && fg.Color.A > 0)
            rPr.Color = new W.Color { Val = Hex(fg.Color) };
        var size = HalfPoints(el.FontSize);
        rPr.FontSize = new W.FontSize { Val = size.ToString(CultureInfo.InvariantCulture) };
        rPr.FontSizeComplexScript = new W.FontSizeComplexScript { Val = size.ToString(CultureInfo.InvariantCulture) };

        if (el.Background is SolidColorBrush bg && bg.Color.A > 0)
        {
            var hex = Hex(bg.Color);
            var name = DocxReader.Highlights.FirstOrDefault(kv => kv.Value.Equals(hex, StringComparison.OrdinalIgnoreCase)).Key;
            if (name != null) rPr.Highlight = new W.Highlight { Val = new EnumValue<W.HighlightColorValues>(new W.HighlightColorValues(name)) };
            else rPr.Shading = new W.Shading { Val = W.ShadingPatternValues.Clear, Color = "auto", Fill = hex };
        }
        if (deco != null && deco.Any(d => d.Location == TextDecorationLocation.Underline)) rPr.Underline = new W.Underline { Val = W.UnderlineValues.Single };

        var variants = Typography.GetVariants(el);
        if (variants == FontVariants.Superscript || (el as Inline)?.BaselineAlignment == BaselineAlignment.Superscript)
            rPr.VerticalTextAlignment = new W.VerticalTextAlignment { Val = W.VerticalPositionValues.Superscript };
        else if (variants == FontVariants.Subscript || (el as Inline)?.BaselineAlignment == BaselineAlignment.Subscript)
            rPr.VerticalTextAlignment = new W.VerticalTextAlignment { Val = W.VerticalPositionValues.Subscript };
        return rPr;
    }

    static string Hex(Color c) => $"{c.R:X2}{c.G:X2}{c.B:X2}";

    static int HalfPoints(double dip) => Math.Max(2, (int)Math.Round(Units.DipToPt(double.IsNaN(dip) ? 14.67 : dip) * 2));

    static string? FirstFont(FontFamily? f)
    {
        var s = f?.Source;
        if (string.IsNullOrWhiteSpace(s)) return null;
        var first = s.Split(',')[0].Trim();
        if (first.StartsWith("Global", StringComparison.OrdinalIgnoreCase)) return "Calibri";
        return first;
    }

    W.Run ImageRun(Image img)
    {
        var (bytes, type) = ImageHelper.Bytes(img);
        var partType = type switch
        {
            "jpeg" => ImagePartType.Jpeg,
            "gif" => ImagePartType.Gif,
            "bmp" => ImagePartType.Bmp,
            _ => ImagePartType.Png
        };
        var part = _main.AddImagePart(partType);
        using (var ms = new MemoryStream(bytes)) part.FeedData(ms);
        var rid = _main.GetIdOfPart(part);
        var w = double.IsNaN(img.Width) ? img.ActualWidth : img.Width;
        var h = double.IsNaN(img.Height) ? img.ActualHeight : img.Height;
        long cx = (long)Math.Round(Math.Max(1, w) * 9525), cy = (long)Math.Round(Math.Max(1, h) * 9525);
        var id = _docPrId++;
        var xml =
            $"<w:drawing xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" " +
            "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" " +
            "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" " +
            "xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\" " +
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
            "<wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\">" +
            $"<wp:extent cx=\"{cx}\" cy=\"{cy}\"/><wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/>" +
            $"<wp:docPr id=\"{id}\" name=\"Bild {id}\"/>" +
            "<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect=\"1\"/></wp:cNvGraphicFramePr>" +
            "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\">" +
            $"<pic:pic><pic:nvPicPr><pic:cNvPr id=\"0\" name=\"bild{id}.{type}\"/><pic:cNvPicPr/></pic:nvPicPr>" +
            $"<pic:blipFill><a:blip r:embed=\"{rid}\"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>" +
            $"<pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{cx}\" cy=\"{cy}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr>" +
            "</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>";
        return new W.Run(new W.Drawing(xml));
    }

    // ------------------------------------------------------------ Tabellen

    W.Table WriteTable(WpfTable t)
    {
        var table = new W.Table();
        var hasLines = t.BorderThickness.Left > 0 || t.BorderThickness.Top > 0 ||
                       t.RowGroups.SelectMany(g => g.Rows).SelectMany(r => r.Cells).Any(c => c.BorderThickness.Bottom > 0 || c.BorderThickness.Right > 0);
        var tblPr = new W.TableProperties(new W.TableWidth { Width = "0", Type = W.TableWidthUnitValues.Auto });
        if (hasLines)
            tblPr.Append(new W.TableBorders(
                new W.TopBorder { Val = W.BorderValues.Single, Size = 4, Color = "000000" },
                new W.LeftBorder { Val = W.BorderValues.Single, Size = 4, Color = "000000" },
                new W.BottomBorder { Val = W.BorderValues.Single, Size = 4, Color = "000000" },
                new W.RightBorder { Val = W.BorderValues.Single, Size = 4, Color = "000000" },
                new W.InsideHorizontalBorder { Val = W.BorderValues.Single, Size = 4, Color = "000000" },
                new W.InsideVerticalBorder { Val = W.BorderValues.Single, Size = 4, Color = "000000" }));
        tblPr.Append(new W.TableLayout { Type = W.TableLayoutValues.Fixed });
        tblPr.Append(new W.TableCellMarginDefault(
            new W.TableCellLeftMargin { Width = 70, Type = W.TableWidthValues.Dxa },
            new W.TableCellRightMargin { Width = 70, Type = W.TableWidthValues.Dxa }));
        table.Append(tblPr);

        var rows = t.RowGroups.SelectMany(g => g.Rows).ToList();
        var colCount = Math.Max(t.Columns.Count, rows.Select(r => r.Cells.Sum(c => Math.Max(1, c.ColumnSpan))).DefaultIfEmpty(1).Max());
        var widths = new List<int>();
        for (var i = 0; i < colCount; i++)
        {
            var w = i < t.Columns.Count && t.Columns[i].Width.IsAbsolute ? Units.DipToTwip(t.Columns[i].Width.Value) : _textWidthTwips / colCount;
            widths.Add(Math.Max(200, w));
        }
        var grid = new W.TableGrid();
        foreach (var w in widths) grid.Append(new W.GridColumn { Width = w.ToString(CultureInfo.InvariantCulture) });
        table.Append(grid);

        var pending = new Dictionary<int, (int rows, int span)>();
        foreach (var row in rows)
        {
            var tr = new W.TableRow();
            var cells = new Queue<System.Windows.Documents.TableCell>(row.Cells);
            var g = 0;
            while (g < colCount && (cells.Count > 0 || pending.ContainsKey(g)))
            {
                if (pending.TryGetValue(g, out var pnd))
                {
                    // Fortsetzung einer vertikal verbundenen Zelle
                    var cpr = new W.TableCellProperties(CellWidth(widths, g, pnd.span));
                    if (pnd.span > 1) cpr.Append(new W.GridSpan { Val = pnd.span });
                    cpr.Append(new W.VerticalMerge());
                    tr.Append(new W.TableCell(cpr, new W.Paragraph()));
                    if (pnd.rows <= 1) pending.Remove(g); else pending[g] = (pnd.rows - 1, pnd.span);
                    g += pnd.span;
                    continue;
                }
                var cell = cells.Dequeue();
                var span = Math.Max(1, cell.ColumnSpan);
                var tcPr = new W.TableCellProperties(CellWidth(widths, g, span));
                if (span > 1) tcPr.Append(new W.GridSpan { Val = span });
                if (cell.RowSpan > 1)
                {
                    tcPr.Append(new W.VerticalMerge { Val = W.MergedCellValues.Restart });
                    pending[g] = (cell.RowSpan - 1, span);
                }
                if (cell.Background is SolidColorBrush bg && bg.Color.A > 0)
                    tcPr.Append(new W.Shading { Val = W.ShadingPatternValues.Clear, Color = "auto", Fill = Hex(bg.Color) });
                var tc = new W.TableCell(tcPr);
                foreach (var b in cell.Blocks.ToList()) WriteBlock(b, tc, null, 0);
                if (tc.LastChild is not W.Paragraph) tc.Append(new W.Paragraph());
                tr.Append(tc);
                g += span;
            }
            table.Append(tr);
        }
        return table;
    }

    static W.TableCellWidth CellWidth(List<int> widths, int start, int span) =>
        new() { Width = widths.Skip(start).Take(span).Sum().ToString(CultureInfo.InvariantCulture), Type = W.TableWidthUnitValues.Dxa };
}
