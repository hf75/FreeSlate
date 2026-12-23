using System.Xml.Linq;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

/// <summary>A paragraph of a text drawn on a sheet, whose properties macros read and change.</summary>
sealed class ParagraphPlace(DrawingText text, XElement paragraph)
{
    static readonly XNamespace A = Dml.A;

    /// <summary>The order the parts of a paragraph's properties stand in (ECMA-376 Part 1, 21.1.2.2.7).</summary>
    static readonly string[] Order = ["lnSpc", "spcBef", "spcAft", "buClrTx", "buClr", "buSzTx", "buSzPct", "buSzPts", "buFontTx", "buFont", "buNone", "buAutoNum", "buChar", "buBlip", "tabLst", "defRPr", "extLst"];

    /// <summary>How far a level of an outline lies behind the one before, in points, where a text says nothing of it.</summary>
    const double Step = 36;

    public DrawingText Text => text;

    public XElement? Properties => paragraph.Element(A + "pPr");

    public string? Said(string name) => (string?)Properties?.Attribute(name);

    public double? Points(string name) => Dml.Number(Properties, name) / 12700;

    public XElement? Part(string name) => Properties?.Element(A + name);

    public void Alter(Action<XElement> change) => text.Change(() => change(DrawingText.MadeParagraph(paragraph)));

    public void Say(string name, string? value) => Alter(p => p.SetAttributeValue(name, value));

    /// <summary>Puts parts in the place of others.</summary>
    public void Put(string[] instead, params XElement[] parts) => Alter(p =>
    {
        p.Elements().Where(e => instead.Contains(e.Name.LocalName)).Remove();
        foreach (var part in parts)
            Dml.Put(p, part, Order);
    });

    public int Level
    {
        get => (int)Dml.Number(Properties, "lvl", 0) + 1;
        set
        {
            var step = (value - Level) * Step;
            // A paragraph that says how far it lies in goes on by the steps between the levels (measured: 18 points and level 2 are 54).
            var left = Points("marL");
            Say("lvl", value == 1 ? null : Dml.Text(value - 1));
            if (left is { } said)
                Say("marL", Dml.Text(Math.Max(0, said + step) * 12700));
        }
    }

    public double Left => Points("marL") ?? (Level - 1) * Step;

    /// <summary>A distance between lines or paragraphs: as a part of the lines' height, or in points; null where nothing is said.</summary>
    public (double Value, bool OfLines)? Space(string name) => Part(name) is not { } space ? null
        : space.Element(A + "spcPct") is { } part ? (Dml.Number(part, "val", 0) / 100000, true) : (Dml.Number(space.Element(A + "spcPts"), "val", 0) / 100, false);

    public void SetSpace(string name, double value, bool ofLines) =>
        Put([name], new XElement(A + name, ofLines ? new XElement(A + "spcPct", new XAttribute("val", Dml.Text(value * 100000))) : new XElement(A + "spcPts", new XAttribute("val", Dml.Text(value * 100)))));

    static readonly string[] Marks = ["buNone", "buAutoNum", "buChar", "buBlip"];

    /// <summary>What stands before the paragraph: the element that says it, null for nothing.</summary>
    public XElement? Mark => Properties?.Elements().FirstOrDefault(e => Marks.Contains(e.Name.LocalName)) is { Name.LocalName: not "buNone" } mark ? mark : null;

    /// <summary>Puts a mark before the paragraph, which then hangs over it where it did not yet.</summary>
    public void SetMark(XElement mark, double hanging)
    {
        Put(Marks, mark);
        if (hanging > 0 && (Points("marL") ?? 0) == 0)
        {
            Say("marL", Dml.Text(hanging * 12700));
            Say("indent", Dml.Text(-hanging * 12700));
        }
        else if (Said("marL") == null)
        {
            Say("marL", "0");
            Say("indent", "0");
        }
    }

    public void DropMark() => Put([.. Marks, "buFont", "buFontTx"], new XElement(A + "buNone"));
}

/// <summary>What a macro reads and changes of paragraphs: the same of all, or what says that they differ.</summary>
abstract class ParagraphPart(VbaObject owner, Workbook book, Func<IReadOnlyList<ParagraphPlace>> paragraphs) : BookPart(book)
{
    public override VbaObject? Parent => owner;

    protected IReadOnlyList<ParagraphPlace> Paragraphs => paragraphs();

    protected Func<IReadOnlyList<ParagraphPlace>> Find => paragraphs;

    protected VbaValue Told(Func<ParagraphPlace, VbaValue> read, VbaValue mixed)
    {
        VbaValue? told = null;
        foreach (var paragraph in paragraphs())
        {
            var next = read(paragraph);
            if (told is { } before && before.ToDouble() != next.ToDouble())
                return mixed;
            told = next;
        }
        return told ?? mixed;
    }

    protected VbaValue Number(Func<ParagraphPlace, double> read) => Told(p => (float)read(p), LookPart.MixedNumber);

    protected VbaValue Choice(Func<ParagraphPlace, int> read) => Told(p => read(p), LookPart.MixedChoice);

    protected VbaValue Tri(Func<ParagraphPlace, bool> read) => Told(p => read(p) ? -1 : 0, LookPart.MixedChoice);

    protected void Each(Action<ParagraphPlace> change)
    {
        foreach (var paragraph in paragraphs())
            change(paragraph);
    }
}

/// <summary>ParagraphFormat2: how paragraphs of a text drawn on a sheet lie.</summary>
sealed class ParagraphFormat2Object(VbaObject owner, Workbook book, Func<IReadOnlyList<ParagraphPlace>> paragraphs) : ParagraphPart(owner, book, paragraphs)
{
    static readonly string[] Ways = ["l", "ctr", "r", "just", "dist", "thaiDist", "justLow"], Lines = ["auto", "base", "ctr", "t", "b"];

    public static readonly VbaType Described = VbaType.Of<ParagraphFormat2Object>("ParagraphFormat2", t =>
    {
        t.Property("Alignment As MsoParagraphAlignment", o => o.Choice(p => Math.Max(0, Array.IndexOf(Ways, p.Said("algn") ?? "l")) + 1), (o, value) =>
        {
            var way = Ways[value.ToInt32() is >= 1 and <= 7 and var number ? number - 1 : throw DrawingErrors.Bad()];
            o.Each(p => p.Say("algn", way));
        });
        t.Property("FirstLineIndent As Single", o => o.Number(p => p.Points("indent") ?? 0), (o, value) => o.Say("indent", value));
        t.Property("LeftIndent As Single", o => o.Number(p => p.Left), (o, value) => o.Say("marL", value));
        t.Property("RightIndent As Single", o => o.Number(p => p.Points("marR") ?? 0), (o, value) => o.Say("marR", value));
        t.Property("IndentLevel As Long", o => o.Told(p => p.Level, 32768), (o, value) =>
        {
            var level = value.ToInt32() is >= 1 and <= 9 and var number ? number : throw DrawingErrors.Bad();
            o.Each(p => p.Level = level);
        });
        // Lines have a height by their letters where nothing is said, and no space between paragraphs.
        foreach (var (name, rule, part, usual, lines) in new[] { ("SpaceBefore", "LineRuleBefore", "spcBef", 0.0, false), ("SpaceAfter", "LineRuleAfter", "spcAft", 0, false), ("SpaceWithin", "LineRuleWithin", "lnSpc", 1, true) })
        {
            t.Property(name + " As Single", o => o.Number(p => p.Space(part)?.Value ?? usual), (o, value) =>
            {
                var number = value.ToDouble() is >= 0 and <= 1584 and var given ? given : throw DrawingErrors.Bad();
                o.Each(p => p.SetSpace(part, number, p.Space(part)?.OfLines ?? lines));
            });
            t.Property(rule + " As MsoTriState", o => o.Tri(p => p.Space(part)?.OfLines ?? lines), (o, value) =>
            {
                var ofLines = LookPart.Flag(value);
                o.Each(p =>
                {
                    if ((p.Space(part)?.OfLines ?? lines) != ofLines)
                        p.SetSpace(part, 0, ofLines);
                });
            });
        }
        t.Property("BaselineAlignment As MsoBaselineAlignment", o => o.Choice(p => p.Said("fontAlgn") is { } said && Array.IndexOf(Lines, said) is > 0 and var at ? at : 5), (o, value) =>
        {
            var number = value.ToInt32() is >= 1 and <= 5 and var given ? given : throw DrawingErrors.Bad();
            o.Each(p => p.Say("fontAlgn", number == 5 ? "auto" : Lines[number]));
        });
        foreach (var (name, attribute) in new[] { ("WordWrap", "latinLnBrk"), ("HangingPunctuation", "hangingPunct"), ("FarEastLineBreakLevel", "eaLnBrk") })
        {
            t.Property(name + " As MsoTriState", o => o.Tri(p => p.Said(attribute) is not ("0" or "false")), (o, value) =>
            {
                var on = LookPart.Flag(value);
                o.Each(p => p.Say(attribute, on ? "1" : "0"));
            });
        }
        t.Property("TextDirection As MsoTextDirection", o => o.Choice(p => p.Said("rtl") switch { null => LookPart.MixedChoice, "1" or "true" => 2, _ => 1 }), (o, value) =>
        {
            var right = value.ToInt32() switch { 1 => false, 2 => true, _ => throw DrawingErrors.Bad() };
            o.Each(p => p.Say("rtl", right ? "1" : "0"));
        });
        t.Get("Bullet As BulletFormat2", o => new BulletFormat2Object(o, o.Book, o.Find));
        t.Get("TabStops As TabStops2", o => new TabStops2Object(o, o.Book, o.Find));
        t.Inherits(Shared);
    });

    void Say(string name, VbaValue value)
    {
        var points = value.ToDouble() is >= -4032 and <= 4032 and var given ? given : throw DrawingErrors.Bad();
        Each(p => p.Say(name, Dml.Text(points * 12700)));
    }

    public override VbaType Type => Described;
}

/// <summary>BulletFormat2: the mark or the number before paragraphs.</summary>
sealed class BulletFormat2Object(VbaObject owner, Workbook book, Func<IReadOnlyList<ParagraphPlace>> paragraphs) : ParagraphPart(owner, book, paragraphs)
{
    static readonly XNamespace A = Dml.A;

    /// <summary>The ways of numbering by their numbers for macros (MsoNumberedBulletStyle), from 0 on, as files name them (ECMA-376 Part 1, 20.1.10.61).</summary>
    static readonly string[] Styles =
    [
        "alphaLcPeriod", "alphaUcPeriod", "arabicParenR", "arabicPeriod", "romanLcParenBoth", "romanLcParenR", "romanLcPeriod", "romanUcPeriod", "alphaLcParenBoth", "alphaLcParenR", "alphaUcParenBoth", "alphaUcParenR",
        "arabicParenBoth", "arabicPlain", "romanUcParenBoth", "romanUcParenR", "ea1ChsPlain", "ea1ChsPeriod", "circleNumDbPlain", "circleNumWdWhitePlain", "circleNumWdBlackPlain", "ea1ChtPlain", "ea1ChtPeriod",
        "arabic1Minus", "arabic2Minus", "hebrew2Minus", "ea1JpnKorPlain", "ea1JpnKorPeriod", "arabicDbPlain", "arabicDbPeriod", "thaiAlphaPeriod", "thaiAlphaParenR", "thaiAlphaParenBoth", "thaiNumPeriod", "thaiNumParenR",
        "thaiNumParenBoth", "hindiAlphaPeriod", "hindiNumPeriod", "ea1JpnChsDbPeriod", "hindiNumParenR", "hindiAlpha1Period",
    ];

    const int Usual = 3, Dot = 8226;

    public static readonly VbaType Described = VbaType.Of<BulletFormat2Object>("BulletFormat2", t =>
    {
        t.Property("Visible As MsoTriState", o => o.Tri(p => p.Mark != null), (o, value) =>
        {
            var on = LookPart.Flag(value);
            o.Each(p =>
            {
                if (!on)
                    p.DropMark();
                else if (p.Mark == null)
                {
                    p.Put(["buFont", "buFontTx"], new XElement(A + "buFont", new XAttribute("typeface", "+mj-lt")));
                    p.SetMark(Numbered(Usual, 1), 18);
                }
            });
        });
        t.Property("Type As MsoBulletType", o => o.Choice(p => p.Mark?.Name.LocalName switch { "buChar" => 1, "buAutoNum" => 2, "buBlip" => 3, _ => 0 }), (o, value) =>
        {
            var kind = value.ToInt32() is >= 0 and <= 2 and var number ? number : throw DrawingErrors.Bad();
            o.Each(p =>
            {
                if (kind == 0)
                    p.DropMark();
                else if (p.Mark?.Name.LocalName != (kind == 1 ? "buChar" : "buAutoNum"))
                    p.SetMark(kind == 1 ? Sign(Dot) : Numbered(Usual, 1), 0);
            });
        });
        t.Property("Character As Long", o => o.Choice(p => p.Mark is { Name.LocalName: "buChar" } mark && (string?)mark.Attribute("char") is { Length: > 0 } sign ? sign[0] : Dot), (o, value) =>
        {
            var sign = value.ToInt32() is > 0 and <= 0xFFFF and var number ? number : throw DrawingErrors.Bad();
            o.Each(p => p.SetMark(Sign(sign), 13.5));
        });
        t.Property("Style As MsoNumberedBulletStyle", o => o.Choice(StyleOf), (o, value) =>
        {
            var style = value.ToInt32() is >= 0 and var number && number < Styles.Length ? number : throw DrawingErrors.Bad();
            o.Each(p => p.SetMark(Numbered(style, StartOf(p)), 18));
        });
        t.Property("StartValue As Long", o => o.Choice(StartOf), (o, value) =>
        {
            var start = value.ToInt32() is >= 1 and <= 32767 and var number ? number : throw DrawingErrors.Bad();
            o.Each(p => p.SetMark(Numbered(StyleOf(p), start), 0));
        });
        // The number the first of the paragraphs has.
        t.Get("Number As Long", o => o.Paragraphs is [var first, ..] ? StartOf(first) : 1);
        t.Property("RelativeSize As Single", o => o.Number(p => Dml.Number(p.Part("buSzPct"), "val", 100000) / 100000), (o, value) =>
        {
            var part = value.ToDouble() is >= 0.25 and <= 4 and var given ? given : throw DrawingErrors.Bad();
            o.Each(p => p.Put(["buSzPct", "buSzPts", "buSzTx"], new XElement(A + "buSzPct", new XAttribute("val", Dml.Text(part * 100000)))));
        });
        foreach (var (name, own, follows) in new[] { ("UseTextColor", "buClr", "buClrTx"), ("UseTextFont", "buFont", "buFontTx") })
        {
            t.Property(name + " As MsoTriState", o => o.Tri(p => p.Part(own) == null), (o, value) =>
            {
                if (LookPart.Flag(value))
                    o.Each(p => p.Put([own, follows], new XElement(A + follows)));
            });
        }
        t.Get("Font As Font2", o => new Font2Object(o, new LookPlaces(o.Book, changes => [.. o.Paragraphs.SelectMany(p => Letters(p).Places(0, 1, changes))])));
        t.Unsupported("Picture", "pictures before paragraphs are kept, but not made");
        t.Inherits(Shared);
    });

    static XElement Numbered(int style, int start) => new(A + "buAutoNum", new XAttribute("type", Styles[style]), start == 1 ? null : new XAttribute("startAt", start));

    static XElement Sign(int sign) => new(A + "buChar", new XAttribute("char", ((char)sign).ToString()));

    static int StyleOf(ParagraphPlace p) => p.Mark is { Name.LocalName: "buAutoNum" } mark ? Math.Max(0, Array.IndexOf(Styles, (string?)mark.Attribute("type"))) : Usual;

    static int StartOf(ParagraphPlace p) => p.Mark is { Name.LocalName: "buAutoNum" } mark ? (int)Dml.Number(mark, "startAt", 1) : 1;

    /// <summary>The mark as a letter of a text of its own, whose font and color are written where paragraphs say those of their marks.</summary>
    static DrawingText Letters(ParagraphPlace p)
    {
        var look = new XElement(A + "rPr", p.Text.Pieces(0, 1).Select(DrawingText.Look).FirstOrDefault()?.Attribute("sz"), p.Part("buClr") is { } color ? new XElement(A + "solidFill", color.Elements()) : null,
            p.Part("buFont") is { } font ? new XElement(A + "latin", font.Attributes()) : null);
        var body = new XElement(Dml.A + "txBody", new XElement(A + "p", new XElement(A + "r", look, new XElement(A + "t", "\u2022"))));
        return new DrawingText(p.Text.Book, () => body, () => body, change => p.Text.Change(() =>
        {
            change();
            if (Dml.Color(look.Element(A + "solidFill")) is { } made)
                p.Put(["buClr", "buClrTx"], new XElement(A + "buClr", new XElement(made)));
            if (look.Element(A + "latin") is { } named)
                p.Put(["buFont", "buFontTx"], new XElement(A + "buFont", named.Attributes()));
        }), () => p.Text.Letters);
    }

    public override VbaType Type => Described;
}

/// <summary>TabStops2: the tab stops of paragraphs.</summary>
sealed class TabStops2Object(VbaObject owner, Workbook book, Func<IReadOnlyList<ParagraphPlace>> paragraphs) : ParagraphPart(owner, book, paragraphs)
{
    static readonly XNamespace A = Dml.A;

    internal static readonly string[] Kinds = ["l", "ctr", "r", "dec"];

    public static readonly VbaType Described = VbaType.Of<TabStops2Object>("TabStops2", t =>
    {
        t.Get("Count As Long", o => o.Stops.Count);
        t.Method("Item(Index) As TabStop2", (o, a) => ArgumentReading.Place(a[0], o.Stops.Count) is >= 0 and var at ? new TabStop2Object(o, at) : throw DrawingErrors.Bad());
        t.Default("Item");
        t.Each(o => Enumerable.Range(0, o.Stops.Count).Select(i => (VbaValue)new TabStop2Object(o, i)));
        t.Method("Add(Type As MsoTabStopType, Position As Single) As TabStop2", (o, a) =>
        {
            var kind = Kinds[a[0].ToInt32() is >= 1 and <= 4 and var number ? number - 1 : throw DrawingErrors.Bad()];
            var place = a[1].ToDouble() is >= 0 and <= 4032 and var points ? Dml.Text(points * 12700) : throw DrawingErrors.Bad();
            o.Each(p =>
            {
                var stops = p.Part("tabLst")?.Elements(A + "tab").Where(e => (string?)e.Attribute("pos") != place).Select(e => new XElement(e)).ToList() ?? [];
                stops.Add(new XElement(A + "tab", new XAttribute("pos", place), new XAttribute("algn", kind)));
                p.Put(["tabLst"], new XElement(A + "tabLst", stops.OrderBy(e => Dml.Number(e, "pos", 0))));
            });
            return new TabStop2Object(o, o.Stops.TakeWhile(e => (string?)e.Attribute("pos") != place).Count());
        });
        t.Property("DefaultSpacing As Single", o => o.Number(p => p.Points("defTabSz") ?? 72), (o, value) =>
        {
            var points = value.ToDouble() is > 0 and <= 4032 and var given ? given : throw DrawingErrors.Bad();
            o.Each(p => p.Say("defTabSz", Dml.Text(points * 12700)));
        });
        t.Inherits(Shared);
    });

    /// <summary>The tab stops of the first of the paragraphs.</summary>
    internal IReadOnlyList<XElement> Stops => Paragraphs is [var first, ..] && first.Part("tabLst") is { } list ? [.. list.Elements(A + "tab")] : [];

    internal void Alter(int index, Action<XElement> change)
    {
        if (Paragraphs is [var first, ..] && Stops.ElementAtOrDefault(index) is { } stop)
            first.Alter(_ => change(stop));
        else
            throw DrawingErrors.Bad();
    }

    public override VbaType Type => Described;
}

/// <summary>TabStop2: a tab stop of a paragraph.</summary>
sealed class TabStop2Object(TabStops2Object stops, int index) : BookPart(stops.Book)
{
    public static readonly VbaType Described = VbaType.Of<TabStop2Object>("TabStop2", t =>
    {
        t.Property("Position As Single", o => (float)(Dml.Number(o.Stop, "pos", 0) / 12700), (o, value) => o.List.Alter(o.Index, stop => stop.SetAttributeValue("pos", Dml.Text(value.ToDouble() * 12700))));
        t.Property("Type As MsoTabStopType", o => Math.Max(0, Array.IndexOf(TabStops2Object.Kinds, (string?)o.Stop.Attribute("algn") ?? "l")) + 1, (o, value) =>
        {
            var kind = TabStops2Object.Kinds[value.ToInt32() is >= 1 and <= 4 and var number ? number - 1 : throw DrawingErrors.Bad()];
            o.List.Alter(o.Index, stop => stop.SetAttributeValue("algn", kind));
        });
        t.Method("Clear", o => o.List.Alter(o.Index, stop =>
        {
            if (stop.Parent!.Elements().Count() == 1)
                stop.Parent.Remove();
            else
                stop.Remove();
        }));
        t.Inherits(Shared);
    });

    TabStops2Object List => stops;

    int Index => index;

    XElement Stop => stops.Stops.ElementAtOrDefault(index) ?? throw DrawingErrors.Bad();

    public override VbaType Type => Described;

    public override VbaObject? Parent => stops;
}
