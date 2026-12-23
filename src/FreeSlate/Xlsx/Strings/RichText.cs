using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Strings;

/// <summary>A piece of a cell's text in one font.</summary>
public sealed record RichTextRun(string Text, CellFont Font);

/// <summary>
/// A text with more than its characters: runs with formatting of their own, or phonetic text beside it. Its markup is
/// kept as it was read (the children of the string item: t, r, rPh, phoneticPr) and written as it is.
/// </summary>
public sealed class RichText
{
    internal RichText(string text, string markup)
    {
        Text = text;
        Markup = markup;
    }

    /// <summary>The characters, without formatting and without the phonetic text.</summary>
    public string Text { get; }

    /// <summary>The children of the string item (si, is) as markup, each with the namespaces it needs.</summary>
    internal string Markup { get; }

    public override string ToString() => Text;

    /// <summary>
    /// Reads a string item (si, is) the reader stands on and moves behind it: a string for plain text, a RichText for
    /// runs and phonetic text.
    /// </summary>
    internal static object Read(XmlReader reader)
    {
        if (reader.IsEmptyElement)
        {
            reader.Read();
            return "";
        }
        var depth = reader.Depth;
        reader.Read();
        string? plain = null, space = null;
        StringBuilder? text = null, markup = null;
        while (reader.Depth > depth)
        {
            if (reader.NodeType != XmlNodeType.Element)
            {
                reader.Read();
                continue;
            }
            switch (reader.LocalName)
            {
                case "t" when markup == null && plain == null:
                    space = reader.NamespaceURI;
                    plain = XString.Decode(XmlOut.ReadText(reader));
                    break;
                case "r" or "t":
                    Begin(ref text, ref markup, plain, space);
                    var preserve = reader.XmlSpace == XmlSpace.Preserve;
                    var run = reader.ReadOuterXml();
                    markup!.Append(run);
                    AppendRunText(run, text!, preserve);
                    break;
                default:
                    // Phonetic runs and properties: kept, not part of the text.
                    Begin(ref text, ref markup, plain, space);
                    markup!.Append(reader.ReadOuterXml());
                    break;
            }
        }
        reader.Read();
        if (markup == null)
            return plain ?? "";
        return new RichText(text!.ToString(), markup.ToString());
    }

    static void Begin(ref StringBuilder? text, ref StringBuilder? markup, string? plain, string? space)
    {
        if (markup != null)
            return;
        text = new StringBuilder(plain);
        markup = new StringBuilder();
        if (plain != null)
        {
            // The text read so far, as markup that names its namespace as the markup kept beside it does.
            markup.Append("<t xmlns=\"");
            XmlOut.Escape(markup, space ?? "", attribute: true);
            markup.Append("\" xml:space=\"preserve\">");
            XmlOut.Escape(markup, XString.Encode(plain), attribute: false);
            markup.Append("</t>");
        }
    }

    /// <summary>The characters of a run (r) or a text (t) given as markup; each text loses the whitespace around it unless it is to be preserved.</summary>
    static void AppendRunText(string markup, StringBuilder text, bool preserve)
    {
        using var reader = XmlReader.Create(new StringReader(markup), XmlOut.Fragment);
        reader.MoveToContent();
        if (reader.LocalName == "t")
        {
            text.Append(XString.Decode(XmlOut.ReadText(reader, preserve)));
            return;
        }
        reader.Read();
        while (!reader.EOF)
        {
            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "t" && reader.Depth == 1)
                text.Append(XString.Decode(XmlOut.ReadText(reader, preserve)));
            else
                reader.Read();
        }
    }

    /// <summary>The runs of the text, each in the font its properties give; a run without any is in the cell's font.</summary>
    /// <param name="usual">The workbook's font (<see cref="Stylesheet.DefaultFont"/>), which gives a run the name and size its properties leave out.</param>
    internal List<RichTextRun> Runs(CellFont font, CellFont usual)
    {
        var runs = new List<RichTextRun>();
        foreach (var element in Elements())
        {
            if (element.Name.LocalName == "t")
                runs.Add(new RichTextRun(XString.Decode(element.Value), font));
            else if (element.Name.LocalName == "r" && Child(element, "t") is { } t)
                runs.Add(new RichTextRun(XString.Decode(t.Value), Child(element, "rPr") is { } properties ? RunFont(properties, usual) : font));
        }
        return runs;
    }

    /// <summary>The children of the string item; none of markup that is none.</summary>
    internal IEnumerable<XElement> Elements()
    {
        try
        {
            return XElement.Parse("<root>" + Markup + "</root>", LoadOptions.PreserveWhitespace).Elements();
        }
        catch (XmlException)
        {
            return [];
        }
    }

    /// <summary>
    /// A text of runs as a cell stores it: a string where all are in the cell's font, else a RichText, written as Excel
    /// writes one: neighbors in the same font are one run, the first has no properties where it is in the cell's font.
    /// </summary>
    /// <param name="space">The namespace of the workbook's elements.</param>
    /// <param name="former">The text the runs are those of, whose phonetic text stays; null where there is none.</param>
    internal static object Of(IReadOnlyList<RichTextRun> runs, CellFont font, string space, RichText? former = null)
    {
        var joined = new List<RichTextRun>();
        foreach (var run in runs)
        {
            if (run.Text.Length == 0)
                continue;
            if (joined.Count > 0 && joined[^1].Font == run.Font)
                joined[^1] = run with { Text = joined[^1].Text + run.Text };
            else
                joined.Add(run);
        }
        var text = string.Concat(joined.Select(r => r.Text));
        var phonetic = former?.Elements().Where(e => e.Name.LocalName is not ("t" or "r")).ToList() ?? [];
        var plain = joined.Count == 0 || joined.Count == 1 && joined[0].Font == font;
        if (plain && phonetic.Count == 0)
            return text;
        XNamespace main = space.Length > 0 ? space : "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        XElement Text(string part) => new(main + "t", SharedStrings.HasBlanks(XString.Encode(part)) ? new XAttribute(XNamespace.Xml + "space", "preserve") : null, XString.Encode(part));
        var elements = plain ? [Text(text)] : joined.Select((run, i) => new XElement(main + "r", i == 0 && run.Font == font ? null : Stylesheet.RunProperties(run.Font, main), Text(run.Text)));
        return new RichText(text, string.Concat(elements.Concat(phonetic).Select(e => e.ToString(SaveOptions.DisableFormatting))));
    }

    static XElement? Child(XElement element, string name) => element.Elements().FirstOrDefault(e => e.Name.LocalName == name);

    /// <summary>
    /// A run's font from its properties (rPr): a name and a size they leave out are those of the workbook's font, not of the
    /// cell's, and a color they do not say is automatic (measured: a bold run of a red cell in Arial 13 is black Calibri 11).
    /// </summary>
    static CellFont RunFont(XElement properties, CellFont usual)
    {
        string? Value(string name) => Child(properties, name)?.Attribute("val")?.Value;
        bool Flag(string name) => Child(properties, name) is { } flag && (string?)flag.Attribute("val") is null or "1" or "true";
        var underline = Child(properties, "u") is { } u
            ? (string?)u.Attribute("val") switch
            {
                null or "single" => UnderlineStyle.Single,
                "double" => UnderlineStyle.Double,
                "singleAccounting" => UnderlineStyle.SingleAccounting,
                "doubleAccounting" => UnderlineStyle.DoubleAccounting,
                _ => UnderlineStyle.None,
            }
            : UnderlineStyle.None;
        return new CellFont
        {
            Name = Value("rFont") ?? usual.Name,
            Size = double.TryParse(Value("sz"), NumberStyles.Float, CultureInfo.InvariantCulture, out var size) && size > 0 ? size : usual.Size,
            Bold = Flag("b"),
            Italic = Flag("i"),
            Strike = Flag("strike"),
            Outline = Flag("outline"),
            Shadow = Flag("shadow"),
            Condense = Flag("condense"),
            Extend = Flag("extend"),
            Underline = underline,
            VerticalAlign = Value("vertAlign") switch
            {
                "superscript" => FontVerticalAlign.Superscript,
                "subscript" => FontVerticalAlign.Subscript,
                _ => FontVerticalAlign.Baseline,
            },
            Scheme = Value("scheme") switch
            {
                "major" => FontScheme.Major,
                "minor" => FontScheme.Minor,
                _ => FontScheme.None,
            },
            Color = Child(properties, "color") is { } color ? RunColor(color) : null,
            Family = int.TryParse(Value("family"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var family) ? family : 0,
            Charset = int.TryParse(Value("charset"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var charset) ? charset : -1,
        };
    }

    /// <summary>A run's color: by red, green and blue, a theme's color with its tint, a palette's, or none for automatic.</summary>
    static StyleColor? RunColor(XElement color)
    {
        var tint = double.TryParse((string?)color.Attribute("tint"), NumberStyles.Float, CultureInfo.InvariantCulture, out var t) ? t : 0;
        if ((string?)color.Attribute("rgb") is { } rgb && uint.TryParse(rgb, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var value))
            return new StyleColor(ColorKind.Rgb, value, tint);
        if ((string?)color.Attribute("theme") is { } theme && uint.TryParse(theme, NumberStyles.Integer, CultureInfo.InvariantCulture, out var index))
            return new StyleColor(ColorKind.Theme, index, tint);
        if ((string?)color.Attribute("indexed") is { } indexed && uint.TryParse(indexed, NumberStyles.Integer, CultureInfo.InvariantCulture, out var number))
            return new StyleColor(ColorKind.Indexed, number, tint);
        return null;
    }
}
