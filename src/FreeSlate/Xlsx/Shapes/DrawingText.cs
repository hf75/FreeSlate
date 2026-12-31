using System.Text;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Shapes;

/// <summary>
/// The text of something drawn: of a shape, a chart's title, a label (ECMA-376 Part 1, 21.1.2). It is one row of characters, counted from 0, in which each paragraph but the last ends with a
/// line feed; a break within a paragraph is a vertical tab, as macros see it (measured: questions/vba/vbaexcel3/04-texts, Breaks).
/// </summary>
/// <param name="home">The workbook or the slide, whose theme gives fonts and colors.</param>
/// <param name="body">The element that holds the paragraphs; null where there is no text yet.</param>
/// <param name="made">The same, made where there is none; called within a change.</param>
/// <param name="change">Does a change, so that it is saved and can be undone.</param>
/// <param name="letters">The reference of the style that gives the letters' font and color; null where there is none.</param>
sealed class DrawingText(IDrawingHome home, Func<XElement?> body, Func<XElement> made, Action<Action> change, Func<XElement?>? letters = null)
{
    static readonly XNamespace A = Dml.A;

    /// <summary>The size of letters nothing is said of, in points.</summary>
    public double UsualSize { get; init; } = 11;

    /// <summary>What a chart says of all its letters, which a piece of it takes over where it says nothing itself, and how much larger its own are; null without a chart.</summary>
    public (Func<XElement?> Look, double Scale)? Above { get; init; }

    /// <summary>Whether letters are bold where nothing is said of them, as those of titles in charts are.</summary>
    public bool UsualBold { get; init; }

    /// <summary>Whether it is a text of a chart: its paragraphs say how all of their letters look, and the letters repeat nothing of it.</summary>
    public bool Charted { get; init; }

    /// <summary>How much larger the letters are than what is said for a whole chart, whose title takes over a size a fifth larger.</summary>
    public double Scale { get; init; } = 1;

    /// <summary>Whether it is a text in a diagram, whose layout sees to the size of its letters, its lines and its turn: these cannot be given to it otherwise (measured: vbaexcel3/40-smartart).</summary>
    public bool Arranged { get; init; }

    /// <summary>The properties of the text as a whole as it is drawn; what is said of them itself goes before them. Null where nothing draws it otherwise.</summary>
    public Func<XElement?>? Drawn { get; init; }

    /// <summary>Writes out a text a chart makes up of itself, before some of its letters are changed.</summary>
    public Action? WriteOut { get; init; }

    public IDrawingHome Home => home;

    /// <summary>The workbook of a text on a sheet.</summary>
    public Workbook Book => (Workbook)home;

    public XElement? Body => body();

    public XElement Made => made();

    public void Change(Action action) => change(action);

    /// <summary>What the style says of the letters: a font of the theme and a color.</summary>
    public XElement? Letters => letters?.Invoke();

    /// <summary>The properties of the text as a whole: where it stands, its margins, its way.</summary>
    public XElement? Frame
    {
        get
        {
            var own = Body?.Element(A + "bodyPr");
            if (Drawn?.Invoke() is not { } drawn)
                return own;
            var told = new XElement(A + "bodyPr", drawn.Attributes(), own?.Elements());
            foreach (var said in own?.Attributes() ?? [])
                told.SetAttributeValue(said.Name, said.Value);
            return told;
        }
    }

    /// <summary>Changes the properties of the text as a whole.</summary>
    public void AlterFrame(Action<XElement> alter) => change(() =>
    {
        var held = Made;
        var frame = held.Element(A + "bodyPr");
        if (frame == null)
            held.AddFirst(frame = new XElement(A + "bodyPr"));
        alter(frame);
    });

    IEnumerable<XElement> All => Body?.Elements(A + "p") ?? [];

    static bool IsPiece(XElement element) => element.Name.LocalName is "r" or "br" or "fld";

    static string Said(XElement piece) => piece.Name.LocalName == "br" ? "\v" : piece.Element(A + "t")?.Value ?? "";

    static int Measure(XElement paragraph) => paragraph.Elements().Where(IsPiece).Sum(p => Said(p).Length);

    /// <summary>How many characters there are, the ends of paragraphs among them.</summary>
    public int Length => Math.Max(0, All.Sum(p => Measure(p) + 1) - 1);

    public string Text
    {
        get
        {
            var made = new StringBuilder();
            foreach (var paragraph in All)
            {
                if (made.Length > 0 || paragraph.ElementsBeforeSelf(A + "p").Any())
                    made.Append('\n');
                foreach (var piece in paragraph.Elements().Where(IsPiece))
                    made.Append(Said(piece));
            }
            return made.ToString();
        }
    }

    /// <summary>The paragraphs that hold some of the characters; the one a place without characters is in.</summary>
    public IReadOnlyList<XElement> Paragraphs(int start, int length)
    {
        var found = new List<XElement>();
        var at = 0;
        foreach (var paragraph in All)
        {
            var end = at + Measure(paragraph);
            if (start <= end && (at < start + length || at <= start))
                found.Add(paragraph);
            at = end + 1;
        }
        return found;
    }

    /// <summary>The places of the paragraphs among the characters: where each begins and how long it is, the character that ends it left out.</summary>
    public IReadOnlyList<(int Start, int Length)> Lines()
    {
        var found = new List<(int, int)>();
        var at = 0;
        foreach (var paragraph in All)
        {
            var length = Measure(paragraph);
            found.Add((at, length));
            at += length + 1;
        }
        return found;
    }

    /// <summary>
    /// What holds the look of some characters: runs, breaks and fields, or the paragraph itself for its end where it has nothing else. A place without characters has the look of the character before it.
    /// </summary>
    /// <param name="start">The first character.</param>
    /// <param name="length">How many.</param>
    /// <param name="splits">Whether runs are cut in two where the characters begin or end within them; only within a change.</param>
    public IReadOnlyList<XElement> Pieces(int start, int length, bool splits = false)
    {
        var found = new List<XElement>();
        XElement? near = null;
        var at = 0;
        foreach (var paragraph in All.ToList())
        {
            var pieces = paragraph.Elements().Where(IsPiece).ToList();
            var begins = at;
            foreach (var each in pieces)
            {
                var piece = each;
                var end = at + Said(piece).Length;
                if (length > 0 && at < start + length && end > start)
                {
                    if (splits && piece.Name.LocalName == "r")
                    {
                        if (at < start)
                            piece = Cut(piece, start - at);
                        if (end > start + length)
                            Cut(piece, start + length - Math.Max(at, start));
                    }
                    found.Add(piece);
                }
                if (at < start && start <= end || near == null && at == start)
                    near = piece;
                at = end;
            }
            if (pieces.Count == 0 && begins >= start && (begins < start + length || begins == start))
                (near, _) = (near ?? paragraph, 0);
            if (pieces.Count == 0 && length > 0 && begins >= start && begins < start + length)
                found.Add(paragraph);
            // The end of a paragraph has the look of the letters before it, but where it has one of its own, which it is given alone (measured: vbaexcel3/31-textplaces, Marks).
            if (pieces.Count > 0 && !Charted && length > 0 && at >= start && at < start + length && (at == start || paragraph.Element(A + "endParaRPr") != null))
                found.Add(paragraph);
            at++;
        }
        if (found.Count == 0 && near != null)
            found.Add(near);
        return found;
    }

    /// <summary>Cuts a run in two after some of its characters and gives the second.</summary>
    static XElement Cut(XElement run, int after)
    {
        var text = run.Element(A + "t")!;
        var rest = new XElement(run);
        var said = text.Value;
        text.Value = said[..after];
        rest.Element(A + "t")!.Value = said[after..];
        run.AddAfterSelf(rest);
        return rest;
    }

    /// <summary>The properties of the letters of a piece, of a paragraph those of its end; null where none are said.</summary>
    public static XElement? Look(XElement piece) => piece.Name.LocalName == "p" ? piece.Element(A + "endParaRPr") ?? piece.Elements().LastOrDefault(IsPiece)?.Element(A + "rPr") : piece.Element(A + "rPr");

    /// <summary>The same, made where there are none.</summary>
    public static XElement MadeLook(XElement piece)
    {
        var said = Look(piece);
        if (said?.Parent == piece)
            return said;
        var look = said != null ? Named(said, "endParaRPr") : new XElement(A + (piece.Name.LocalName == "p" ? "endParaRPr" : "rPr"));
        if (piece.Name.LocalName == "p")
            piece.Add(look);
        else
            piece.AddFirst(look);
        return look;
    }

    /// <summary>Takes the look of a paragraph's end away that is the one of the letters before it, as Excel leaves it out; called within a change.</summary>
    /// <param name="piece">What was changed: the paragraph or a piece of it.</param>
    public static void Settle(XElement piece)
    {
        var paragraph = piece.Name.LocalName == "p" ? piece : piece.Parent;
        if (paragraph?.Element(A + "endParaRPr") is { } end && paragraph.Elements().LastOrDefault(IsPiece) is { } last && Same(end, last.Element(A + "rPr")))
            end.Remove();
    }

    /// <summary>The properties of a paragraph, made where there are none.</summary>
    public static XElement MadeParagraph(XElement paragraph)
    {
        if (paragraph.Element(A + "pPr") is { } properties)
            return properties;
        paragraph.AddFirst(properties = new XElement(A + "pPr"));
        return properties;
    }

    /// <summary>What a paragraph says of its letters by default, made where it says nothing.</summary>
    public static XElement MadeUsual(XElement paragraph)
    {
        var properties = MadeParagraph(paragraph);
        if (properties.Element(A + "defRPr") is { } there)
            return there;
        var made = new XElement(A + "defRPr");
        if (properties.Element(A + "extLst") is { } last)
            last.AddBeforeSelf(made);
        else
            properties.Add(made);
        return made;
    }

    /// <summary>What is said of the letters by default in the paragraph of a piece or in the whole text; null where nothing is.</summary>
    public XElement? Usual(XElement piece)
    {
        var paragraph = piece.Name.LocalName == "p" ? piece : piece.Parent;
        if (paragraph?.Element(A + "pPr")?.Element(A + "defRPr") is { } own)
            return own;
        var level = (int)Dml.Number(paragraph?.Element(A + "pPr"), "lvl", 0) + 1;
        return Body?.Element(A + "lstStyle")?.Elements().FirstOrDefault(e => e.Name.LocalName == $"lvl{level}pPr" || e.Name.LocalName == "defPPr")?.Element(A + "defRPr");
    }

    /// <summary>
    /// Puts a text in the place of some characters: it looks like the first of them, or like the character before it where it takes the place of none. A carriage return begins a paragraph like the one it is
    /// in, a line feed stays within the letters and a vertical tab is a break (measured).
    /// </summary>
    public void Replace(int start, int length, string text)
    {
        text = text.Replace("\r\n", "\r", StringComparison.Ordinal);
        change(() =>
        {
            WriteOut?.Invoke();
            var held = Made;
            if (!held.Elements(A + "p").Any())
                held.Add(new XElement(A + "p"));
            start = Math.Clamp(start, 0, Length);
            length = Math.Clamp(length, 0, Length - start);
            var look = Pieces(start, length).FirstOrDefault() is { } like ? Look(like) : null;
            var paragraphs = Paragraphs(start, length);
            // Where the end of a paragraph goes, what follows it joins it.
            if (All.ToList() is var all && all.IndexOf(paragraphs[^1]) is var final && final < all.Count - 1 && Lines()[final] is var (from, count) && start + length > from + count)
                paragraphs = [.. paragraphs, all[final + 1]];
            var first = paragraphs[0];
            var begins = Lines()[All.TakeWhile(p => p != first).Count()].Start;
            // The characters before the place and those behind it, cut out of the paragraphs they are in.
            var (before, behind) = (new List<XElement>(), new List<XElement>());
            var at = begins;
            foreach (var paragraph in paragraphs)
            {
                foreach (var piece in paragraph.Elements().Where(IsPiece))
                {
                    var end = at + Said(piece).Length;
                    if (at < start)
                        before.Add(end <= start ? new XElement(piece) : Part(piece, 0, start - at));
                    if (end > start + length)
                        behind.Add(at >= start + length ? new XElement(piece) : Part(piece, start + length - at, end - start - length));
                    at = end;
                }
                at++;
            }
            var properties = first.Element(A + "pPr");
            var ends = Charted ? null : Look(paragraphs[^1]);
            var last = first;
            var lines = text.Split('\r');
            for (var i = 0; i < lines.Length; i++)
            {
                var pieces = new List<XElement>();
                if (i == 0)
                    pieces.AddRange(before);
                var parts = lines[i].Split('\v');
                for (var k = 0; k < parts.Length; k++)
                {
                    if (k > 0)
                        pieces.Add(new XElement(A + "br", look == null ? null : Named(look, "rPr")));
                    if (parts[k].Length > 0)
                        pieces.Add(new XElement(A + "r", look == null ? null : Named(look, "rPr"), new XElement(A + "t", parts[k])));
                }
                if (i == lines.Length - 1)
                    pieces.AddRange(behind);
                Join(pieces);
                // The last paragraph ends as the one did in which the characters ended, the others as what is put in looks.
                var end = i == lines.Length - 1 && ends != null ? ends : look;
                var paragraph = new XElement(A + "p", properties == null ? null : new XElement(properties), pieces,
                    end == null || pieces.Count > 0 && (Charted || Same(end, pieces[^1].Element(A + "rPr"))) ? null : Named(end, "endParaRPr"));
                last.AddAfterSelf(paragraph);
                last = paragraph;
            }
            foreach (var paragraph in paragraphs)
                paragraph.Remove();
        });
    }

    static XElement Named(XElement look, string name) => new(A + name, look.Attributes(), look.Elements());

    static XElement Part(XElement piece, int from, int length)
    {
        var part = new XElement(piece);
        if (part.Element(A + "t") is { } text)
            text.Value = text.Value.Substring(from, length);
        return part;
    }

    /// <summary>Runs that look the same beside one another become one.</summary>
    static void Join(List<XElement> pieces)
    {
        for (var i = pieces.Count - 1; i > 0; i--)
        {
            var (one, other) = (pieces[i - 1], pieces[i]);
            if (one.Name.LocalName != "r" || other.Name.LocalName != "r" || !Alike(one, other))
                continue;
            one.Element(A + "t")!.Value += other.Element(A + "t")!.Value;
            pieces.RemoveAt(i);
        }
    }

    static bool Alike(XElement one, XElement other) => Same(Look(one), Look(other));

    /// <summary>Whether two looks are the same, that of a run and that of a paragraph's end, too.</summary>
    static bool Same(XElement? one, XElement? other) => (one, other) switch { (null, null) => true, ({ } a, { } b) => XNode.DeepEquals(Named(a, "rPr"), Named(b, "rPr")), _ => false };

    /// <summary>Joins the runs of the whole text that look the same; called within a change.</summary>
    public void Join()
    {
        foreach (var paragraph in All)
        {
            foreach (var run in paragraph.Elements(A + "r").ToList())
            {
                if (run.Parent != null && run.PreviousNode is XElement { Name.LocalName: "r" } one && Alike(one, run))
                {
                    one.Element(A + "t")!.Value += run.Element(A + "t")!.Value;
                    run.Remove();
                }
            }
        }
    }

    /// <summary>Where runs of letters that look alike lie among some characters; one goes on over the end of a paragraph (measured).</summary>
    public IReadOnlyList<(int Start, int Length)> Runs(int start, int length)
    {
        var found = new List<(int Start, int Length)>();
        XElement? before = null;
        var at = 0;
        foreach (var paragraph in All)
        {
            foreach (var piece in paragraph.Elements().Where(IsPiece))
            {
                var end = at + Said(piece).Length;
                var (from, to) = (Math.Max(at, start), Math.Min(end, start + length));
                if (from < to)
                {
                    if (before != null && Alike(before, piece))
                        found[^1] = (found[^1].Start, to - found[^1].Start);
                    else
                        found.Add((from, to - from));
                    before = piece;
                }
                at = end;
            }
            // The end of a paragraph belongs to the run before it, or is one of its own where it looks otherwise.
            if (at >= start && at < start + length && !Charted)
            {
                if (before != null && Alike(before, paragraph))
                    found[^1] = (found[^1].Start, at + 1 - found[^1].Start);
                else
                    found.Add((at, 1));
                before = paragraph;
            }
            at++;
        }
        return found;
    }

    /// <summary>The places the letters' fills, lines and effects are said at.</summary>
    /// <param name="start">The first character.</param>
    /// <param name="length">How many.</param>
    /// <param name="splits">Whether they are about to be changed: runs are cut then, within a change of its own.</param>
    public IReadOnlyList<LetterPlace> Places(int start, int length, bool splits)
    {
        IReadOnlyList<XElement> pieces = [];
        if (splits && Charted && start <= 0 && start + length >= Length)
        {
            // The paragraphs say it for all of their letters; those that say something of their own have to be told, too.
            var whole = new List<LetterPlace>();
            change(() =>
            {
                var held = Made;
                if (!held.Elements(A + "p").Any())
                    held.Add(new XElement(A + "p"));
                foreach (var paragraph in All.ToList())
                {
                    whole.Add(new LetterPlace(this, paragraph, true));
                    whole.AddRange(paragraph.Elements().Where(p => IsPiece(p) && Look(p) is { } own && (own.HasElements || own.Attributes().Any(a => a.Name.LocalName is not ("lang" or "altLang" or "dirty" or "err"))))
                        .Select(p => new LetterPlace(this, p)));
                }
            });
            return whole;
        }
        if (splits)
        {
            change(() =>
            {
                var held = Made;
                if (!held.Elements(A + "p").Any())
                    held.Add(new XElement(A + "p"));
                pieces = Pieces(start, length, true);
                // What is said of the whole text is said of its last end, too, where that has a look of its own.
                if (!Charted && start <= 0 && start + length >= Length && All.LastOrDefault() is { } last && last.Elements().Any(IsPiece) && last.Element(A + "endParaRPr") != null && !pieces.Contains(last))
                    pieces = [.. pieces, last];
            });
        }
        else
            pieces = Pieces(start, length);
        // A piece of a chart whose letters are the chart's own tells theirs.
        if (!splits && Charted && pieces.Count == 0)
            pieces = [new XElement(A + "p")];
        return [.. pieces.Select(p => new LetterPlace(this, p))];
    }
}

/// <summary>Where the look of some letters of a text is said.</summary>
/// <param name="text">The text.</param>
/// <param name="piece">What the letters are in: a run, or the paragraph where it has none.</param>
/// <param name="usual">Whether it is said for a whole paragraph, whose letters take it over.</param>
sealed class LetterPlace(DrawingText text, XElement piece, bool usual = false) : FormatPlace(text.Home, () => usual ? piece.Element(Dml.A + "pPr")?.Element(Dml.A + "defRPr") : DrawingText.Look(piece),
    () => usual ? DrawingText.MadeUsual(piece) : DrawingText.MadeLook(piece), usual || text.Charted ? text.Change : change => text.Change(() =>
    {
        change();
        DrawingText.Settle(piece);
    }), Dml.LetterOrder)
{
    static readonly XNamespace A = Dml.A;

    public DrawingText Text => text;

    /// <summary>What the look is of: a run, a break, a field, or a paragraph for its end.</summary>
    public XElement Piece => piece;

    public override bool IsText => true;

    XElement? Usual => text.Usual(piece);

    /// <summary>An attribute of the look, or what is said by default; null where nothing is said.</summary>
    public string? Said(string name) => (string?)Properties?.Attribute(name) ?? (string?)Usual?.Attribute(name) ?? (string?)Above?.Attribute(name) ?? (name == "b" && text.UsualBold ? "1" : null);

    public double? Number(string name) => Dml.Number(Properties, name) ?? Dml.Number(Usual, name) ?? (Dml.Number(Above, name) is { } above ? name == "sz" ? above * text.Above!.Value.Scale : above : null);

    XElement? Above => text.Above?.Look();

    /// <summary>A part of the look, or what is said by default.</summary>
    public XElement? Part(string name) => Properties?.Element(A + name) ?? Usual?.Element(A + name) ?? Above?.Element(A + name);

    public void Say(string name, string? value) => Change(() => Made.SetAttributeValue(name, value));

    /// <summary>The letters' own fill, or by default that of the style, whose color the reference of its fonts gives; black without one.</summary>
    public override XElement? StyledFill => (Dml.Fill(Usual) ?? Dml.Fill(Above)) is { } usual ? usual
        : new XElement(A + "solidFill", Dml.Color(text.Letters) is { } color ? new XElement(color) : new XElement(A + "schemeClr", new XAttribute("val", "tx1")));

    public override XElement? StyledLine => Usual?.Element(A + "ln");

    public override XElement? StyledEffects => Usual?.Element(A + "effectLst");

    /// <summary>The name of the font for latin letters, with the theme's in the place of a reference to it.</summary>
    public string FontName
    {
        get
        {
            var said = (string?)Part("latin")?.Attribute("typeface");
            var theme = Colors.Theme;
            return said switch
            {
                null => (string?)text.Letters?.Attribute("idx") == "major" ? theme.MajorLatin : theme.MinorLatin,
                "+mn-lt" => theme.MinorLatin,
                "+mj-lt" => theme.MajorLatin,
                _ => said,
            };
        }
    }

    public double Size => Number("sz") is { } size ? size / 100 : text.UsualSize;

    /// <summary>What the markup says for a size, in hundredths of a point; where the size is given to a whole chart, its title gets a fifth more.</summary>
    public double SizeIn(double points) => points * 100 * text.Scale;
}
