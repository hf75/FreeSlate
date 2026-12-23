using System.Text;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// The text of a shape as the format keeps it ([MS-XLS] 2.4.329 TxO): one text whose paragraphs and lines end with a line
/// feed, the fonts its parts begin with, and one place for all of it, the first paragraph's. What paragraphs have beside
/// that (bullets, indents, spacing, a place of their own) and what runs have that a font of a cell has not is only in the
/// shape's own markup, which Excel keeps beside every text. Measured with 120 texts that differ in one trait each.
/// </summary>
sealed class ShapeWords
{
    const int Lock = 0x7F, Id = 0x80, Left = 0x81, Top = 0x82, Right = 0x83, Bottom = 0x84, Wrap = 0x85, Anchor = 0x87, Flow = 0x88, Direction = 0x8B, Marks = 0xBF,
        ArtText = 0xC0, ArtSize = 0xC3, ArtFont = 0xC5, ArtMarks = 0xFF;

    /// <summary>The most characters a text of a shape has here; its record counts them in two bytes.</summary>
    const int Longest = 65_535;

    /// <summary>Where nothing says a size, Excel shows 11 points.</summary>
    const double UsualSize = 11;

    readonly StringBuilder text = new();
    readonly List<(int Start, int Font)> fonts = [];
    readonly XElement? place;
    readonly StyleTable styles;
    readonly ColorContext colors;
    readonly XElement? list, style;

    /// <summary>How the text is aligned and turned, as the record holds it.</summary>
    readonly int across, down, turn;

    /// <summary>The preset of the path the text runs along (WordArt); null for a text that runs straight.</summary>
    public string? Path { get; }

    /// <summary>The proportions the path is given.</summary>
    public XElement? PathGuides { get; }

    /// <summary>What the first run says of its letters, which fills and lines a text along a path.</summary>
    public XElement? Letters { get; }

    ShapeWords(XElement body, XElement? style, StyleTable styles, ColorContext colors)
    {
        (this.styles, this.colors, this.style) = (styles, colors, style);
        place = BookWriter.Child(body, "bodyPr");
        list = BookWriter.Child(body, "lstStyle");
        var paragraphs = BookWriter.Children(body, "p").ToList();
        var first = true;
        foreach (var paragraph in paragraphs)
        {
            if (!first)
                Add("\n", BookWriter.Child(paragraph.ElementsBeforeSelf().Last(e => e.Name.LocalName == "p"), "endParaRPr"), paragraph, breaks: true);
            first = false;
            foreach (var part in paragraph.Elements())
            {
                switch (part.Name.LocalName)
                {
                    case "r" or "fld":
                        Letters ??= BookWriter.Child(part, "rPr");
                        Add(BookWriter.Child(part, "t")?.Value.ReplaceLineEndings("\n") ?? "", BookWriter.Child(part, "rPr"), paragraph);
                        break;
                    case "br":
                        Add("\n", BookWriter.Child(part, "rPr"), paragraph);
                        break;
                }
            }
        }
        var warp = BookWriter.Child(place, "prstTxWarp");
        if (paragraphs.Count == 1 && BookWriter.Text(warp, "prst") is { } name and not "textNoShape" && ShapeForms.Of(name) != null)
            (Path, PathGuides) = (name, BookWriter.Child(warp, "avLst"));

        // The lines run where the text's direction says; the paragraphs' own place is along them, the box's across.
        var settings = BookWriter.Child(paragraphs.FirstOrDefault(), "pPr");
        var level = BookWriter.Child(list, "lvl1pPr");
        var align = BookWriter.Text(settings, "algn") ?? BookWriter.Text(level, "algn") ?? (BookWriter.Flag(settings, "rtl") || BookWriter.Flag(level, "rtl") ? "r" : "l");
        var along = align switch { "ctr" or "justLow" or "thaiDist" => 2, "r" => 3, "just" => 4, "dist" => 7, _ => 1 };
        var block = BookWriter.Text(place, "anchor") switch { "ctr" => 2, "b" => 3, _ => 1 };
        if (BookWriter.Flag(place, "anchorCtr"))
            along = 2;
        var (flow, mirrored) = BookWriter.Text(place, "vert") switch
        {
            "vert" or "eaVert" => (3, true),
            "vert270" => (2, false),
            "wordArtVert" => (1, false),
            "wordArtVertRtl" => (1, true),
            _ => (0, false),
        };
        static int Mirrored(int side) => side switch { 1 => 3, 3 => 1, _ => side };
        turn = flow;
        (across, down) = flow switch
        {
            0 => (along, block),
            2 => (block, Mirrored(along)),
            _ => (mirrored ? Mirrored(block) : block, along),
        };
    }

    /// <summary>A shape's text; null for a shape without one, or with nothing but empty paragraphs.</summary>
    /// <param name="body">The text (xdr:txBody).</param>
    /// <param name="style">The shape's style, whose font and color a run has that says none.</param>
    public static ShapeWords? Read(XElement? body, XElement? style, StyleTable styles, ColorContext colors)
    {
        if (body == null || !body.Descendants().Any(e => e.Name.LocalName == "t" && e.Value.Length > 0))
            return null;
        var words = new ShapeWords(body, style, styles, colors);
        return words.text.Length > 0 ? words : null;
    }

    public string Text => text.ToString();

    /// <summary>Where each font begins, and its number.</summary>
    public IReadOnlyList<(int Start, int Font)> Fonts => fonts;

    /// <summary>How the text is aligned, as the marks of its record say it, and how it is turned.</summary>
    public (int Marks, int Turned) Lies => (across << 1 | down << 4, turn);

    // ----------------------------------------------------------------------------------------------------------------
    // Fonts

    void Add(string words, XElement? run, XElement paragraph, bool breaks = false)
    {
        if (words.Length == 0 || text.Length + words.Length > Longest)
            return;
        // The end of a paragraph has the font before it; that of an empty one its own.
        if (!breaks || fonts.Count == 0 || text[^1] == '\n')
        {
            var font = Font(run, paragraph);
            if (fonts.Count == 0 || fonts[^1].Font != font)
                fonts.Add((text.Length, font));
        }
        text.Append(words);
    }

    /// <summary>The number of the font of a run: what it says itself, else its paragraph's list level, else the shape's style.</summary>
    int Font(XElement? run, XElement paragraph)
    {
        var settings = BookWriter.Child(paragraph, "pPr");
        var level = BookWriter.Whole(settings, "lvl", 0, 8) ?? 0;
        XElement?[] sources =
        [
            run,
            BookWriter.Child(settings, "defRPr"),
            BookWriter.Child(BookWriter.Child(list, $"lvl{level + 1}pPr"), "defRPr"),
        ];
        string? Said(string name) => sources.Select(s => BookWriter.Text(s, name)).FirstOrDefault(v => v != null);
        XElement? Told(params string[] names) => sources.Select(s => s?.Elements().FirstOrDefault(e => names.Contains(e.Name.LocalName))).FirstOrDefault(e => e != null);

        var reference = BookWriter.Child(style, "fontRef");
        var name = BookWriter.Text(Told("sym"), "typeface") ?? BookWriter.Text(Told("latin"), "typeface") ?? (BookWriter.Text(reference, "idx") == "major" ? "+mj-lt" : "+mn-lt");
        var color = Told("solidFill", "gradFill", "noFill", "pattFill", "blipFill", "grpFill") switch
        {
            null => colors.ResolveChild(reference) ?? colors.Theme.Colors.GetValueOrDefault("dk1", RgbColor.Black),
            { Name.LocalName: "solidFill" } fill => colors.ResolveChild(fill) ?? RgbColor.Black,
            _ => default(RgbColor?),
        };
        var raised = sources.Select(s => BookWriter.Number(s, "baseline")).FirstOrDefault(v => v != null) ?? 0;
        return styles.Font(new CellFont
        {
            Name = colors.Theme.ResolveTypeface(name) is { Length: > 0 } family ? family : colors.Theme.MinorLatin,
            Size = Math.Clamp((sources.Select(s => BookWriter.Number(s, "sz")).FirstOrDefault(v => v != null) ?? UsualSize * 100) / 100, 1, 409),
            Bold = Said("b") is "1" or "true",
            Italic = Said("i") is "1" or "true",
            Strike = Said("strike") is not (null or "noStrike"),
            Underline = Said("u") switch { null or "none" => UnderlineStyle.None, "dbl" => UnderlineStyle.Double, _ => UnderlineStyle.Single },
            VerticalAlign = raised > 0 ? FontVerticalAlign.Superscript : raised < 0 ? FontVerticalAlign.Subscript : FontVerticalAlign.Baseline,
            Color = color is { } ink ? StyleColor.FromRgb(Rgb(ink)) : null,
            Family = 0,
            Charset = 0,
        });
    }

    static uint Rgb(RgbColor color)
    {
        static uint Byte(double part) => (uint)Math.Round(Math.Clamp(part, 0, 1) * 255, MidpointRounding.AwayFromZero);
        return Byte(color.R) << 16 | Byte(color.G) << 8 | Byte(color.B);
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Properties and records

    /// <summary>Says in a shape's properties that it has a text, and how the text lies in it.</summary>
    /// <param name="id">A number of the shape's own for its text.</param>
    public void Set(ShapeProperties properties, int id)
    {
        properties.Marks(Lock, Path != null ? 0x0004_0004u : 0x0004_0000u).Set(Id, id).Set(Direction, 2);
        if (BookWriter.Text(place, "wrap") == "none")
            properties.Set(Wrap, 2);
        if (Path != null)
        {
            Along(properties);
            return;
        }
        var middle = BookWriter.Flag(place, "anchorCtr");
        if (BookWriter.Text(place, "anchor") switch { "t" or null => middle ? 3 : 0, "ctr" => middle ? 4 : 1, "b" => middle ? 5 : 2, _ => 0 } is > 0 and var anchor)
            properties.Set(Anchor, anchor);
        if (turn switch { 1 => 5, 2 => 2, 3 => 3, _ => 0 } is > 0 and var flow)
            properties.Set(Flow, flow);
        // Insets of its own, where they are not what every text box has.
        const int Side = 91_440, Edge = 45_720;
        var own = false;
        foreach (var (name, number, usual) in ((string, int, int)[])[("lIns", Left, Side), ("tIns", Top, Edge), ("rIns", Right, Side), ("bIns", Bottom, Edge)])
        {
            if (BookWriter.Whole(place, name, -51_206_400, 51_206_400) is { } inset && inset != usual)
            {
                properties.Set(number, inset);
                own = true;
            }
        }
        // A box that is as large as its text and does not wrap it grows with it; one that wraps it does not in this format.
        var grows = BookWriter.Child(place, "spAutoFit") != null && BookWriter.Text(place, "wrap") == "none";
        properties.Marks(Marks, own ? grows ? 0x0006_0002u : 0x0006_0000u : grows ? 0x001F_001Au : 0x001F_0018u);
    }

    /// <summary>A text along a path (WordArt): text, font and marks stand among the properties.</summary>
    void Along(ShapeProperties properties)
    {
        const int UsualSize = 36;
        properties.Marks(Marks, 0x0006_0000).Text(ArtText, text + "\r");
        var size = (BookWriter.Number(Letters, "sz") ?? 1100) / 100;
        if (size != UsualSize)
            properties.Set(ArtSize, (int)Math.Round(Math.Clamp(size, 1, 4000) * 65_536));
        properties.Text(ArtFont, colors.Theme.ResolveTypeface(BookWriter.Text(BookWriter.Child(Letters, "latin"), "typeface") ?? "+mn-lt") is { Length: > 0 } family ? family : colors.Theme.MinorLatin);
        var marks = 0xE2BB_4202;
        if (BookWriter.Flag(Letters, "b"))
            marks |= 0x20;
        if (BookWriter.Flag(Letters, "i"))
            marks |= 0x10;
        if (BookWriter.Text(Letters, "u") is not (null or "none"))
            marks |= 0x08;
        if (BookWriter.Text(Letters, "strike") is not (null or "noStrike"))
            marks |= 0x01;
        properties.Marks(ArtMarks, marks);
    }

    /// <summary>The record of the text and, behind it, its characters and fonts.</summary>
    /// <param name="link">The cell whose text it shows, as tokens; null for none.</param>
    /// <param name="locked">Whether the text is locked when the sheet is protected.</param>
    public void Write(BiffWriter output, FormulaTokens? link, bool locked)
    {
        var marks = (Path != null ? 1 : across) << 1 | (Path != null ? 1 : down) << 4 | (locked ? 0x200 : 0);
        Write(output, Path != null ? "" : text.ToString(), fonts, marks, Path != null ? 0 : turn, link);
    }

    /// <summary>The record of a text with its characters and fonts.</summary>
    /// <param name="fonts">Where each font begins, and its number.</param>
    /// <param name="marks">How the text is aligned and whether it is locked.</param>
    /// <param name="turn">How it is turned.</param>
    /// <param name="link">The cell whose text it shows; null for none.</param>
    /// <param name="role">What a button does in a dialog.</param>
    /// <param name="key">The letter that reaches a control with the keyboard; 0 for none.</param>
    public static void Write(BiffWriter output, string words, IReadOnlyList<(int Start, int Font)> fonts, int marks, int turn, FormulaTokens? link, int role = 0, int key = 0)
    {
        output.Begin(Rt.TxO).U16(marks).U16(turn).U16(role).U16(key).U16(0);
        output.U16(words.Length).U16(words.Length == 0 ? 0 : (fonts.Count + 1) * 8).U16(0);
        ObjectFormula(output, link);
        output.End();
        if (words.Length == 0)
            return;
        Characters(output, words);
        output.Begin(Rt.Continue);
        foreach (var (start, font) in fonts)
            output.U16(start).U16(font).U32(0);
        output.U16(words.Length).Zeros(6).End();
    }

    /// <summary>The characters of a text behind its record: in records of their own, each with the mark of how wide they are.</summary>
    public static void Characters(BiffWriter output, string words)
    {
        var wide = !BiffWriter.IsNarrow(words);
        var most = (BiffWriter.Largest - 1) / (wide ? 2 : 1);
        for (var at = 0; at < words.Length; at += most)
            output.Begin(Rt.Continue).U8(wide ? 1 : 0).Characters(words.AsSpan(at, Math.Min(most, words.Length - at)), wide).End();
    }

    /// <summary>A formula of an object ([MS-XLS] 2.5.187 ObjFmla): its length, of an even number of bytes, then the tokens with their own.</summary>
    public static void ObjectFormula(BiffWriter output, FormulaTokens? formula)
    {
        if (formula is not { } tokens)
        {
            output.U16(0);
            return;
        }
        var length = 6 + tokens.Parsed.Length + tokens.Extra.Length;
        output.U16(length + (length & 1)).U16(tokens.Parsed.Length).U32(0).Bytes(tokens.Parsed).Bytes(tokens.Extra).Zeros(length & 1);
    }
}
