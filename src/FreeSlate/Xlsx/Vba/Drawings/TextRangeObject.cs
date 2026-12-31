using System.Text;
using System.Xml.Linq;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

/// <summary>Some characters of a text drawn on a sheet, counted from 0; without a length all that follow, however many there will be.</summary>
sealed class TextSpan(DrawingText text, int start = 0, int? length = null)
{
    public DrawingText Text => text;

    public int Start { get; set; } = start;

    public int? Length { get; set; } = length;

    /// <summary>The place as it is now, within the text.</summary>
    public (int Start, int Length) Now
    {
        get
        {
            var all = text.Length;
            var from = Math.Clamp(Start, 0, all);
            return (from, Math.Clamp(Length ?? all, 0, all - from));
        }
    }

    public string Read() => Now is var (from, count) ? text.Text.Substring(from, count) : "";

    /// <summary>Puts a text in the place of the characters, which it then stands for.</summary>
    /// <param name="value">The text.</param>
    /// <param name="keepsEnd">
    /// Whether the end of a paragraph that is the last of the characters stays, with its look, as it does where a macro gives a part of a text another one and does not delete it; only an end alone takes its
    /// place (measured).
    /// </param>
    public void Write(string value, bool keepsEnd = false)
    {
        var (from, count) = Now;
        var before = text.Length;
        text.Replace(from, keepsEnd && Length != null && value is not ("\r" or "\r\n") && count > 0 && text.Text[from + count - 1] == '\n' ? count - 1 : count, value);
        if (Length != null)
            Length = count + text.Length - before;
    }
}

/// <summary>An object whose text is drawn in lines: a point or a shape of a diagram.</summary>
interface IDrawsText
{
    /// <summary>Lays the lines out, and how many characters they have before the object's own; null where no shape shows its text, or several do.</summary>
    (Func<DrawnLetters> Letters, int Before)? Drawn { get; }
}

/// <summary>TextRange2: characters of the text of shapes, whole paragraphs, words, runs or any, with their looks.</summary>
/// <param name="parent">The frame of the text.</param>
/// <param name="book">The workbook.</param>
/// <param name="characters">The characters: of one text, or of each shape of a ShapeRange; none for a shape that shows no words, though it could.</param>
/// <param name="unit">What Count counts and an index means; nothing for characters asked for as one.</param>
sealed class TextRange2Object(VbaObject parent, Workbook book, IReadOnlyList<TextSpan> characters, TextRange2Object.Unit unit = TextRange2Object.Unit.None) : BookPart(book)
{
    /// <summary>The pieces a text is taken apart into.</summary>
    public enum Unit { None, Paragraph, Sentence, Word, Character, Line, Run, Formula }

    public static readonly VbaType Described = VbaType.Of<TextRange2Object>("TextRange2", t =>
    {
        t.Property("Text As String", o => o.Text, (o, value) => o.Each(s => s.Write(value.ToText(), true)));
        t.Default("Text");
        t.Get("Length As Long", o => o.First.Now.Length);
        t.Get("Start As Long", o => o.First.Now.Start + 1);

        // The pieces of the text.
        t.Get("Count As Long", o => o.Kind == Unit.None ? 1 : o.Pieces(o.Kind).Count);
        t.Method("Item(Index) As TextRange2", (o, a) => o.Item(a[0]));
        t.Each(o => o.Kind == Unit.None ? [o] : o.Pieces(o.Kind).Select(p => (VbaValue)o.Part(p.Start, p.Length)));
        foreach (var (name, unit) in new[] { ("Paragraphs", Unit.Paragraph), ("Sentences", Unit.Sentence), ("Words", Unit.Word), ("Characters", Unit.Character), ("Lines", Unit.Line), ("Runs", Unit.Run) })
            t.Get(name + "([Start As Long = -1], [Length As Long = -1]) As TextRange2", (o, a) => o.Some(unit, a.Whole(0, -1), a.Whole(1, -1)));

        // Looks.
        t.Get("Font As Font2", o => new Font2Object(o, new LookPlaces(o.Book, o.Letters)));
        t.Get("ParagraphFormat As ParagraphFormat2", o => new ParagraphFormat2Object(o, o.Book, () => [.. o.Spans.SelectMany(s => s.Text.Paragraphs(s.Now.Start, s.Now.Length).Select(p => new ParagraphPlace(s.Text, p)))]));
        t.Property("LanguageID As MsoLanguageID", o => Languages.Number(o.Letters(false).OfType<LetterPlace>().FirstOrDefault()?.Said("lang")), (o, value) =>
        {
            var name = Languages.Name(value.ToInt32()) ?? throw DrawingErrors.Bad();
            foreach (var place in o.Letters(true).OfType<LetterPlace>())
                place.Say("lang", name);
        });
        t.Method("RtlRun", o => o.Turn(true));
        t.Method("LtrRun", o => o.Turn(false));

        // Changes.
        t.Method("InsertAfter([NewText As String = \"\"]) As TextRange2", (o, a) => o.Insert(o.First.Now.Start + o.First.Now.Length, a.Text(0) ?? "", true));
        t.Method("InsertBefore([NewText As String = \"\"]) As TextRange2", (o, a) => o.Insert(o.First.Now.Start, a.Text(0) ?? "", false));
        t.Method("InsertSymbol(FontName As String, CharNumber As Long, [Unicode As MsoTriState = 0]) As TextRange2", (o, a) =>
        {
            var made = o.Insert(o.First.Now.Start + o.First.Now.Length, ((char)(a[1].ToInt32() & 0xFFFF)).ToString(), true);
            foreach (var place in made.Letters(true).OfType<LetterPlace>())
                place.Change(() => Font2Object.SayFont(place, "sym", a[0].ToText()));
            return made;
        });
        t.Method("Delete", o => o.Each(s => s.Write("")));
        t.Method("TrimText As TextRange2", o => o.First.Read().TrimEnd(' ', '\t', '\n', '\v').Length is var length ? o.Part(o.First.Now.Start, length) : null);
        t.Method("ChangeCase(Type As MsoTextChangeCase)", (o, a) =>
        {
            var kind = a[0].ToInt32() is var number and >= 1 and <= 5 ? number : throw DrawingErrors.Bad();
            o.Each(s => Rewrite(s, Cased(s.Read(), kind)));
        });
        t.Method("AddPeriods", o => o.Lines((_, line) => line.Length == 0 || line[^1] is '.' or '!' or '?' ? line : line + "."));
        t.Method("RemovePeriods", o => o.Lines((_, line) => line.EndsWith('.') ? line[..^1] : line));
        t.Method("Find(FindWhat As String, [After As Long = 0], [MatchCase As MsoTriState = 0], [WholeWords As MsoTriState = 0]) As TextRange2", (o, a) =>
            o.Seek(a[0].ToText(), a.Whole(1, 0), a.Flag(2, false), a.Flag(3, false)) is { } at ? o.Part(at, a[0].ToText().Length) : o.Part(o.First.Now.Start, 0));
        t.Method("Replace(FindWhat As String, ReplaceWhat As String, [After As Long = 0], [MatchCase As MsoTriState = 0], [WholeWords As MsoTriState = 0]) As TextRange2", (o, a) =>
        {
            if (o.Seek(a[0].ToText(), a.Whole(2, 0), a.Flag(3, false), a.Flag(4, false)) is not { } at)
                return VbaValue.Nothing;
            var found = o.Part(at, a[0].ToText().Length);
            found.First.Write(a[1].ToText());
            return found;
        });
        t.Method("Select", _ => { });
        t.Harmless("Select");
        t.Refused("Cut, Copy, Paste, PasteSpecial", "texts within shapes have no clipboard here");
        t.Get("MathZones([Start As Long = -1], [Length As Long = -1]) As TextRange2", o => o.Part(o.First.Now.Start, 0, Unit.Formula));
        t.Method("InsertChartField(ChartFieldType As MsoChartFieldType, [Formula As String = \"\"], [Position As Long = -1]) As TextRange2", (_, _) => throw DrawingErrors.Bad());

        // Where it lies on its sheet.
        t.Get("BoundLeft As Single", o => (float)o.Around.Left);
        t.Get("BoundTop As Single", o => (float)o.Around.Top);
        t.Get("BoundWidth As Single", o => (float)o.Around.Width);
        t.Get("BoundHeight As Single", o => (float)o.Around.Height);
        t.Method("RotatedBounds(ByRef X1 As Single, ByRef Y1 As Single, ByRef X2 As Single, ByRef Y2 As Single, ByRef X3 As Single, ByRef Y3 As Single, ByRef x4 As Single, ByRef y4 As Single)", (o, a) =>
        {
            var (letters, start, end) = o.Drawn;
            var corners = letters.Turned(start, end) ?? throw DrawingErrors.Failed();
            for (var i = 0; i < corners.Length; i++)
            {
                a.Set(i * 2, (float)corners[i].X);
                a.Set(i * 2 + 1, (float)corners[i].Y);
            }
        });
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override VbaObject? Parent => parent;

    /// <exception cref="VbaException">Error 424: there are none.</exception>
    IReadOnlyList<TextSpan> Spans => characters.Count > 0 ? characters : throw ExcelErrors.Deleted();

    Unit Kind => unit;

    /// <summary>The first text. Of the points one shape of a diagram shows together no single one can be told (measured).</summary>
    TextSpan First => !IsShared ? Spans[0] : throw DrawingErrors.Bad();

    bool IsShared => Spans is [{ Text.Arranged: true }, _, ..];

    /// <summary>What draws the text, and how many characters it draws before it; nothing where that is a part of a chart, or are several shapes.</summary>
    (Func<DrawnLetters> Letters, int Before)? Shown
    {
        get
        {
            for (VbaObject? owner = parent; owner is ExcelObject held && !ReferenceEquals(held, held.Parent); owner = held.Parent)
            {
                if (owner is IDrawsText shows)
                    return shows.Drawn;
                if (owner is ShapeSet set)
                    return set.Drawings is [{ Kind: DrawingKind.Shape } drawing] ? (() => new DrawnLetters(drawing), 0) : null;
            }
            return null;
        }
    }

    /// <summary>
    /// The lines of the text as they are drawn, and the characters among those of the drawn text; the whole text has the end of its last paragraph too (measured). Only shapes tell where their lines are.
    /// </summary>
    (DrawnLetters Letters, int Start, int End) Drawn
    {
        get
        {
            var (letters, before) = Shown ?? throw DrawingErrors.Failed();
            var (start, length) = First is { Start: 0, Length: null } all ? (0, all.Now.Length + 1) : First.Now;
            return (letters(), before + start, before + start + length);
        }
    }

    (double Left, double Top, double Width, double Height) Around => Drawn is var (letters, start, end) && end > start ? letters.Around(start, end) ?? throw DrawingErrors.Failed() : throw DrawingErrors.Failed();

    void Each(Action<TextSpan> change)
    {
        foreach (var span in Spans)
            change(span);
    }

    string Text => IsShared ? throw DrawingErrors.Bad() : Spans.Select(s => s.Read()).Distinct(StringComparer.Ordinal).ToArray() is [var one] ? one : "";

    IReadOnlyList<FormatPlace> Letters(bool changes) => [.. Spans.SelectMany(s => s.Text.Places(s.Now.Start, s.Now.Length, changes))];

    TextRange2Object Part(int start, int length, Unit unit = Unit.None) => new(parent, Book, [new TextSpan(First.Text, start, length)], unit);

    // ---- Pieces

    /// <summary>Where the pieces of a kind lie within the characters.</summary>
    List<(int Start, int Length)> Pieces(Unit unit)
    {
        var (start, length) = First.Now;
        var text = First.Text;
        switch (unit)
        {
            case Unit.Formula:
                return [];
            case Unit.Line:
                // Lines are those drawn, each with the end of the line or paragraph that ends it; an empty one at the end of the text is none (measured).
                var (letters, before) = Shown ?? throw new VbaException(-2147418113, "Catastrophic failure");
                return [.. letters().Lines.Select(l => (Start: Math.Max(l.Start - before, start), End: Math.Min(l.End - before, start + length))).Where(l => l.End > l.Start).Select(l => (l.Start, l.End - l.Start))];
            case Unit.Run:
                return [.. text.Runs(start, length)];
            case Unit.Character:
                return [.. Enumerable.Range(start, length).Select(i => (i, 1))];
            case Unit.Paragraph:
            {
                // A paragraph has the break that ends it; a text without letters has one, but for a point of a diagram (measured).
                var lines = text.Lines();
                return [.. lines.Select((l, i) => (l.Start, l.Length + (i < lines.Count - 1 ? 1 : 0))).Where(l => l.Start < start + length && l.Item2 + l.Start > start || lines.Count == 1 && !text.Arranged)
                    .Select(l => (Math.Max(l.Start, start), Math.Min(l.Start + l.Item2, start + length) - Math.Max(l.Start, start)))];
            }
        }
        var (said, found, at) = (text.Text.Substring(start, length), new List<(int, int)>(), 0);
        while (at < said.Length)
        {
            var from = at;
            if (IsBreak(said[at]))
            {
                at++;
                continue;
            }
            switch (unit)
            {
                case Unit.Sentence:
                    while (at < said.Length && !IsBreak(said[at]) && said[at] is not ('.' or '!' or '?'))
                        at++;
                    while (at < said.Length && said[at] is '.' or '!' or '?')
                        at++;
                    while (at < said.Length && said[at] == ' ')
                        at++;
                    break;
                default:
                    // Punctuation is a word of its own, and spaces belong to the word before them (measured: "fox", ". ", "It ").
                    var letters = IsLetter(said[at]);
                    while (at < said.Length && !IsBreak(said[at]) && said[at] != ' ' && IsLetter(said[at]) == letters)
                        at++;
                    while (at < said.Length && said[at] == ' ')
                        at++;
                    break;
            }
            found.Add((start + from, at - from));
        }
        return found;
    }

    static bool IsBreak(char c) => c is '\n' or '\v';

    static bool IsLetter(char c) => char.IsLetterOrDigit(c) || c is '\'' or '_' or '\u2019';

    /// <summary>Pieces from one on, as one range; all without a number.</summary>
    TextRange2Object Some(Unit unit, int from, int count)
    {
        if (from == -1 && count == -1)
            return new TextRange2Object(parent, Book, [.. Spans.Select(s => new TextSpan(s.Text, s.Start, s.Length))], unit);
        var pieces = unit == Unit.Line && Shown == null ? throw DrawingErrors.Bad() : Pieces(unit);
        (from, count) = (from == -1 ? 1 : from, count == -1 ? 1 : count);
        if (from < 1 || count < 0 || from - 1 + count > pieces.Count)
            throw DrawingErrors.Bad();
        if (count == 0)
            return Part(pieces[from - 1].Start, 0, unit);
        var (first, last) = (pieces[from - 1], pieces[from - 2 + count]);
        return Part(first.Start, last.Start + last.Length - first.Start, unit);
    }

    VbaValue Item(VbaValue index)
    {
        var pieces = unit == Unit.None ? [First.Now] : Pieces(unit);
        return ArgumentReading.Place(index, pieces.Count) is >= 0 and var at ? Part(pieces[at].Start, pieces[at].Length) : throw DrawingErrors.Bad();
    }

    // ---- Changes

    /// <summary>Puts a text before or behind the characters, which grow by it; what is given back stands for it.</summary>
    TextRange2Object Insert(int at, string text, bool behind)
    {
        var made = new TextSpan(First.Text, at, 0);
        made.Write(text);
        if (First.Length is { } length)
            First.Length = length + made.Now.Length;
        return Part(at, made.Now.Length);
    }

    /// <summary>Puts letters in the place of as many others, each with the look of the one before it.</summary>
    static void Rewrite(TextSpan span, string text)
    {
        var (from, _) = span.Now;
        foreach (var (start, length) in span.Text.Runs(from, text.Length).ToList())
        {
            foreach (var part in Between(text, start - from, length))
                span.Text.Replace(from + part.Start, part.Length, text.Substring(part.Start, part.Length));
        }
    }

    /// <summary>The pieces between the breaks of a text.</summary>
    static IEnumerable<(int Start, int Length)> Between(string text, int start, int length)
    {
        for (var at = start; at < start + length;)
        {
            var end = at;
            while (end < start + length && !IsBreak(text[end]))
                end++;
            if (end > at)
                yield return (at, end - at);
            at = end + 1;
        }
    }

    static string Cased(string text, int kind)
    {
        var made = new StringBuilder(text.Length);
        var begins = true;
        foreach (var c in text)
        {
            made.Append(kind switch
            {
                1 => begins ? char.ToUpperInvariant(c) : char.ToLowerInvariant(c),
                2 => char.ToLowerInvariant(c),
                3 => char.ToUpperInvariant(c),
                4 => begins ? char.ToUpperInvariant(c) : char.ToLowerInvariant(c),
                _ => char.IsUpper(c) ? char.ToLowerInvariant(c) : char.ToUpperInvariant(c),
            });
            // A sentence begins behind a mark that ends one, a word of a title behind anything that is no letter.
            begins = kind == 4 ? !IsLetter(c) : c is '.' or '!' or '?' || IsBreak(c) || begins && !char.IsLetterOrDigit(c);
        }
        return made.ToString();
    }

    /// <summary>Changes the text of each paragraph; the letters added look like those before them.</summary>
    void Lines(Func<int, string, string> change) => Each(span =>
    {
        foreach (var (start, length) in span.Text.Lines().Reverse())
        {
            var (from, count) = span.Now;
            if (start > from + count || start + length < from)
                continue;
            var line = span.Text.Text.Substring(start, length);
            var made = change(start, line);
            if (made.Length > line.Length)
                span.Text.Replace(start + length, 0, made[line.Length..]);
            else if (made.Length < line.Length)
                span.Text.Replace(start + made.Length, line.Length - made.Length, "");
            if (span.Length is { } held)
                span.Length = held + made.Length - line.Length;
        }
    });

    /// <summary>Where a text is found behind a place within the characters; null where it is not.</summary>
    int? Seek(string text, int after, bool matchCase, bool wholeWords)
    {
        var said = First.Read();
        for (var at = Math.Max(0, after); text.Length > 0 && at <= said.Length - text.Length; at++)
        {
            at = said.IndexOf(text, at, matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase);
            if (at < 0)
                return null;
            if (!wholeWords || (at == 0 || !IsLetter(said[at - 1])) && (at + text.Length == said.Length || !IsLetter(said[at + text.Length])))
                return First.Now.Start + at;
        }
        return null;
    }

    void Turn(bool rightToLeft) => Each(span => span.Text.Change(() =>
    {
        foreach (var paragraph in span.Text.Paragraphs(span.Now.Start, span.Now.Length))
            DrawingText.MadeParagraph(paragraph).SetAttributeValue("rtl", rightToLeft ? "1" : "0");
    }));
}

/// <summary>The numbers Windows has for the languages texts are marked with ([MS-LCID]); those of the languages Office is sold in.</summary>
static class Languages
{
    const string Known = "ar-SA 1025|bg-BG 1026|ca-ES 1027|zh-TW 1028|cs-CZ 1029|da-DK 1030|de-DE 1031|el-GR 1032|en-US 1033|es-ES 3082|fi-FI 1035|fr-FR 1036|he-IL 1037|hu-HU 1038|is-IS 1039|it-IT 1040|"
        + "ja-JP 1041|ko-KR 1042|nl-NL 1043|nb-NO 1044|pl-PL 1045|pt-BR 1046|ro-RO 1048|ru-RU 1049|hr-HR 1050|sk-SK 1051|sq-AL 1052|sv-SE 1053|th-TH 1054|tr-TR 1055|uk-UA 1058|sl-SI 1060|et-EE 1061|lv-LV 1062|"
        + "lt-LT 1063|vi-VN 1066|hi-IN 1081|zh-CN 2052|de-CH 2055|en-GB 2057|es-MX 2058|fr-BE 2060|it-CH 2064|nl-BE 2067|pt-PT 2070|de-AT 3079|en-AU 3081|fr-CA 3084|en-CA 4105|fr-CH 4108|en-NZ 5129|en-IE 6153";

    static readonly (string Name, int Number)[] All = [.. Known.Split('|').Select(l => l.Split(' ')).Select(l => (l[0], int.Parse(l[1], System.Globalization.CultureInfo.InvariantCulture)))];

    /// <summary>The number of a language; 1033, English, where a text names none, and 0 for one not listed.</summary>
    public static int Number(string? name) => name == null ? 1033 : Array.Find(All, l => string.Equals(l.Name, name, StringComparison.OrdinalIgnoreCase)).Number;

    public static string? Name(int number) => Array.Find(All, l => l.Number == number).Name;
}
