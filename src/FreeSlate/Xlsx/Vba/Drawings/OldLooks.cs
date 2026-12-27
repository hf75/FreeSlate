using System.Xml.Linq;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

// The looks of what is drawn as macros of old ask for them: Font, Interior, Border and Characters of shapes and of pieces of charts. Cells have objects of the same names; here less is told through them,
// and where letters differ other values than Null (measured with the letters of shapes).

/// <summary>Font: how letters drawn on a sheet or in a chart look.</summary>
sealed class DrawnFontObject(VbaObject owner, LookPlaces places) : LookPart(owner, places)
{
    static readonly Choices<string> Lines = new(("none", -4142), ("sng", 2), ("dbl", -4119), ("sng", 4), ("dbl", 5));

    public static readonly VbaType Described = VbaType.Of<DrawnFontObject>("Font", t =>
    {
        t.Property("Name", o => o.Letters.Select(p => p.FontName).Distinct(StringComparer.Ordinal).ToArray() is [var one] ? one : "", (o, value) =>
        {
            var font = value.ToText();
            o.Each(p => p.Change(() => Font2Object.SayFont((LetterPlace)p, "latin", font)));
        });
        t.Property("Size", o => o.First.Size, (o, value) =>
        {
            var points = value.ToDouble() is >= 1 and <= 409 and var given ? given : throw ExcelErrors.CannotSet("Size", "Font");
            o.Each(p => ((LetterPlace)p).Say("sz", Dml.Text(((LetterPlace)p).SizeIn(points))));
        });
        foreach (var (name, attribute) in new[] { ("Bold", "b"), ("Italic", "i") })
        {
            t.Property(name, o => o.All(attribute), (o, value) =>
            {
                var on = value.ToBoolean();
                o.Each(p => ((LetterPlace)p).Say(attribute, on ? "1" : "0"));
            });
        }
        t.Property("FontStyle", o => (o.All("b"), o.All("i")) switch { (true, true) => "Bold Italic", (true, _) => "Bold", (_, true) => "Italic", _ => "Regular" }, (o, value) =>
        {
            var words = value.ToText();
            bool Says(params string[] any) => any.Any(word => words.Contains(word, StringComparison.OrdinalIgnoreCase));
            var (bold, italic) = (Says("bold", "fett"), Says("italic", "kursiv", "oblique"));
            o.Each(p =>
            {
                ((LetterPlace)p).Say("b", bold ? "1" : "0");
                ((LetterPlace)p).Say("i", italic ? "1" : "0");
            });
        });
        t.Property("Underline", o => Lines.Of(o.First.Said("u") is { } line and not "none" ? line.StartsWith("dbl", StringComparison.Ordinal) ? "dbl" : "sng" : "none"), (o, value) =>
        {
            var line = Lines.Get(value.Kind == VbaKind.Boolean ? value.ToBoolean() ? 2 : -4142 : value, "Underline", "Font");
            o.Each(p => ((LetterPlace)p).Say("u", line));
        });
        t.Property("Strikethrough", o => o.First.Said("strike") is "sngStrike" or "dblStrike", (o, value) =>
        {
            var on = value.ToBoolean();
            o.Each(p => ((LetterPlace)p).Say("strike", on ? "sngStrike" : "noStrike"));
        });
        foreach (var (name, offset) in new[] { ("Superscript", 30000), ("Subscript", -25000) })
        {
            t.Property(name, o => Math.Sign(o.First.Number("baseline") ?? 0) == Math.Sign(offset), (o, value) =>
            {
                var on = value.ToBoolean();
                o.Each(p => ((LetterPlace)p).Say("baseline", Dml.Text(on ? offset : 0)));
            });
        }
        t.Property("Color", o => o.Told(p => new FillFormat(p).Fore.Value ?? MixedColor, o.Letters.Any(p => p.Text.Charted) ? 0 : MixedColor), (o, value) => o.Paint(DrawnColors.Of(value)));
        t.Property("ColorIndex", o => o.Told(p => DrawnColors.IndexOf(p.Book, new FillFormat(p).Fore, Dml.Fill(p.Properties) != null) is { } index ? index : throw DrawingErrors.Failed(), default) is { IsEmpty: false } index
            ? index : throw DrawingErrors.Failed(), (o, value) =>
        {
            if (value.ToInt32() is Colors.Automatic or 0)
                o.Each(p => p.Change(() => p.Properties?.Elements().Where(e => e.Name.LocalName is "noFill" or "solidFill" or "gradFill" or "pattFill" or "blipFill").Remove()));
            else
                o.Paint(DrawnColors.OfIndex(o.Book, value, "Font"));
        });
        t.Get("ThemeColor", _ => throw ExcelErrors.CannotGet("ThemeColor", "Font"));
        t.Let("ThemeColor", (o, value) =>
        {
            var number = value.ToInt32();
            o.Each(p => new FillFormat(p).Fore.Set(DrawingColors.Theme(number) ?? throw ExcelErrors.CannotSet("ThemeColor", "Font")));
        });
        t.Property("TintAndShade", o => o.Number(p => DrawingColors.Tint(new FillFormat(p).Fore.Element)), (o, value) =>
        {
            var tint = value.ToDouble() is >= -1 and <= 1 and var given ? given : throw ExcelErrors.CannotSet("TintAndShade", "Font");
            o.Each(p => new FillFormat(p).Fore.Alter(c => DrawingColors.SetTint(c, tint)));
        });
        t.Property("ThemeFont As XlThemeFont", _ => 0, (o, value) =>
        {
            var font = value.ToInt32() switch { 1 => "+mj-lt", 2 => "+mn-lt", 0 => null, _ => throw ExcelErrors.CannotSet("ThemeFont", "Font") };
            if (font != null)
                o.Each(p => p.Change(() => Font2Object.SayFont((LetterPlace)p, "latin", font)));
        });
        // The ground of letters, outlines and shadows of old are gone from what is drawn: programs may say something of them, and nothing changes.
        t.Get("Background", o => o.First.Text.Charted ? Colors.Automatic : throw ExcelErrors.CannotGet("Background", "Font"));
        t.Let("Background", (_, _) => { });
        t.Property("OutlineFont", _ => false, (_, _) => { });
        t.Property("Shadow", _ => false, (_, _) => { });
        t.Harmless("Background, OutlineFont, Shadow");
        t.Inherits(Shared);
    });

    IEnumerable<LetterPlace> Letters => Places.Find(false).Cast<LetterPlace>();

    LetterPlace First => Letters.FirstOrDefault() ?? throw ExcelErrors.Failed();

    bool All(string name)
    {
        var any = false;
        foreach (var place in Letters)
        {
            if (place.Said(name) is not ("1" or "true"))
                return false;
            any = true;
        }
        return any;
    }

    void Paint(int color) => Each(p => new FillFormat(p).Fore.Set(DrawingColors.Rgb(color)));

    public override VbaType Type => Described;
}

/// <summary>What the numbers of colors mean for what is drawn.</summary>
static class DrawnColors
{
    /// <summary>A color given as a number.</summary>
    public static int Of(VbaValue value) => (int)((long)value.ToDouble() & 0xFFFFFF);

    /// <summary>A color of the palette by its index.</summary>
    public static int OfIndex(Workbook book, VbaValue value, string type) => value.ToInt32() is >= 1 and <= Colors.Count and var index ? Colors.OfIndex(book, index) : throw ExcelErrors.CannotSet("ColorIndex", type);

    /// <summary>The index of a color: that of the one it is a lighter or a darker form of, automatic for black nobody chose (both measured); null for none.</summary>
    public static int? IndexOf(Workbook book, ColorSlot slot, bool chosen)
    {
        if (slot.Value is not { } value)
            return null;
        if (value == 0 && !chosen)
            return Colors.Automatic;
        if (slot.Element is { } color && DrawingColors.Tint(color) != 0)
        {
            var plain = new XElement(color);
            DrawingColors.SetTint(plain, 0);
            value = DrawingColors.Value(book.DrawingColors, plain);
        }
        return Colors.Nearest(book, value);
    }
}

/// <summary>Interior: the fill of a shape or of a piece of a chart.</summary>
sealed class DrawnInteriorObject(VbaObject owner, LookPlaces places) : LookPart(owner, places)
{
    /// <summary>The patterns of cells with those of drawings that are made for them (measured: vbaexcel3/11, Patterned).</summary>
    static readonly (int Number, int Drawn)[] Patterns = [(-4126, 9), (-4125, 7), (-4124, 4), (17, 3), (18, 2), (-4128, 13), (-4166, 14), (-4121, 15), (-4162, 16), (9, 17), (10, 18), (11, 19), (12, 20), (13, 21), (14, 22), (15, 23), (16, 5)];

    /// <summary>What each of the 54 patterns of drawings is called among those of cells (measured: vbaexcel3/11, AllPatterns).</summary>
    static readonly int[] PatternNumbers = [18, 18, 17, -4124, 16, 16, -4125, -4126, -4126, -4126, -4126, -4126, -4128, -4166, -4121, -4162, 9, 10, 11, 12, 13, 14, 15, 17, -4121, -4162, 14, 13, 12, 11, 12, 11, 16, 15, 15, 9, 17, 13, 9, 13, 13, 9, 9, 14,
        13, 14, 13, 13, 11, 12, 15, 13, -4162, 13];

    public static readonly VbaType Described = VbaType.Of<DrawnInteriorObject>("Interior", t =>
    {
        t.Property("Color", o => o.Counted(o.Told(p => o.Places.FillOf(p) is { } usual ? usual.Fill ?? 0xFFFFFF : o.Places.Automatic != null && !new FillFormat(p).Visible ? MixedChoice : Ground(p).Value ?? MixedColor, MixedColor)), (o, value) => o.Paint(DrawnColors.Of(value)));
        t.Property("ColorIndex", o => o.Told(p => o.Places.FillOf(p) != null ? Colors.Automatic : new FillFormat(p) is not { Visible: true } ? Colors.None : p is NotePlace { Box.HasHintFill: true } ? HintGround : p is NotePlace { Box.HasPaperFill: true } ? Colors.Automatic : p.Properties is { } said && Dml.Fill(said) == null ? Colors.Automatic
            : DrawnColors.IndexOf(p.Book, Ground(p), true) ?? Colors.None, Colors.None), (o, value) =>
        {
            switch (value.ToInt32())
            {
                case Colors.None or 0:
                    o.Each(p => new FillFormat(p).Visible = false);
                    break;
                case Colors.Automatic:
                    o.Each(Automatic);
                    break;
                default:
                    o.Paint(DrawnColors.OfIndex(o.Book, value, "Interior"));
                    break;
            }
        });
        t.Property("Pattern", o => o.Told(p => o.Places.FillOf(p) != null ? Colors.Automatic : new FillFormat(p) is var fill && !fill.Visible ? o.Places.Automatic != null ? 1 : Colors.None : fill.Kind == FillSort.Patterned
            ? PatternNumbers.ElementAtOrDefault(fill.Pattern - 1) is not 0 and var number ? number : -4125 : Dml.Fill(p.Properties) == null ? Colors.Automatic : 1, Colors.None), (o, value) =>
        {
            switch (value.ToInt32())
            {
                case Colors.None:
                    o.Each(p => new FillFormat(p).Visible = false);
                    break;
                case Colors.Automatic:
                    o.Each(Automatic);
                    break;
                case 1:
                    o.Each(p => new FillFormat(p).MakeSolid());
                    break;
                case 4000 or 4001:
                    throw ExcelErrors.Invalid();
                default:
                    var number = value.ToInt32();
                    var name = FillFormat.PatternName(Array.Find(Patterns, p => p.Number == number).Drawn) ?? throw ExcelErrors.CannotSet("Pattern", "Interior");
                    o.Each(p =>
                    {
                        // The color of the fill is that of the pattern's lines, on white (measured: vbaexcel3/11, Patterned).
                        var fill = new FillFormat(p);
                        fill.MakePattern(name);
                        fill.Back.Set(DrawingColors.Rgb(0xFFFFFF));
                    });
                    break;
            }
        });
        t.Property("PatternColor", o => o.Told(p => o.Places.FillOf(p) != null ? 0xFFFFFF : new FillFormat(p) is { Kind: FillSort.Patterned } fill ? o.Behind(fill).Value ?? 0 : 0, 0), (o, value) => o.Line(DrawnColors.Of(value)));
        t.Property("PatternColorIndex", o => o.Told(p => new FillFormat(p) is { Kind: FillSort.Patterned } fill ? DrawnColors.IndexOf(p.Book, o.Behind(fill), true) ?? Colors.Automatic : Colors.Automatic, Colors.Automatic), (o, value) =>
            o.Line(value.ToInt32() is Colors.Automatic or Colors.None or 0 ? 0 : DrawnColors.OfIndex(o.Book, value, "Interior")));
        t.Get("ThemeColor", o => o.Told(p => DrawingColors.ThemeNumber(Ground(p).Element) is > 0 and var number ? number : throw ExcelErrors.CannotGet("ThemeColor", "Interior"), MixedChoice));
        t.Let("ThemeColor", (o, value) =>
        {
            var number = value.ToInt32();
            if (!o.IsOfNote)
                o.Each(p => Ground(p).Set(DrawingColors.Theme(number) ?? throw ExcelErrors.CannotSet("ThemeColor", "Interior")));
        });
        t.Property("TintAndShade", o => o.IsOfNote ? 0d : o.Number(p => DrawingColors.Tint(Ground(p).Element)), (o, value) =>
        {
            var tint = value.ToDouble() is >= -1 and <= 1 and var given ? given : throw ExcelErrors.CannotSet("TintAndShade", "Interior");
            if (!o.IsOfNote)
                o.Each(p => Ground(p).Alter(c => DrawingColors.SetTint(c, tint)));
        });
        t.Property("InvertIfNegative", o => o.Owner.Type.Find("InvertIfNegative") != null && o.Owner.Call("InvertIfNegative").ToBoolean(), (o, value) =>
        {
            if (o.Owner.Type.Find("InvertIfNegative") != null)
                o.Owner.Let("InvertIfNegative", value.ToBoolean());
        });
        // Excel has them for the fills of cells alone (measured: vbaexcel3/36, Grounds).
        t.Fails("PatternThemeColor, PatternTintAndShade, Gradient", () => ExcelErrors.Failed());
        t.Inherits(Shared);
    });

    /// <summary>The colors Windows has for the ground and the letters of hints, which the box of a new note has: among the numbers of colors (measured: vbaexcel3/30, Chosen).</summary>
    internal const int HintGround = 73, HintInk = 74;

    /// <summary>Takes away what is said of a fill: the style or the chart gives it. The box of a note has the color of paper then (measured).</summary>
    static void Automatic(FormatPlace place)
    {
        if (place.IsNote)
            {
            new FillFormat(place).Visible = true;
            new FillFormat(place).MakeSolid();
            ((NotePlace)place).Box.PaintPaper();
        }
        else
            place.Change(() => Dml.Fill(place.Properties)?.Remove());
    }

    /// <summary>The color of the fill, or of the lines of its pattern.</summary>
    static ColorSlot Ground(FormatPlace place) => new FillFormat(place).Fore;

    /// <summary>What PatternColor is: the color behind the lines of a pattern in charts; of a shape it is that of the lines as well (measured: vbaexcel3/11, Patterned and AllPatterns).</summary>
    ColorSlot Behind(FillFormat fill) => Places.Automatic != null ? fill.Back : fill.Fore;

    void Paint(int color) => Each(p =>
    {
        if (new FillFormat(p).Kind is not (FillSort.Solid or FillSort.Patterned))
            new FillFormat(p).MakeSolid();
        Ground(p).Set(DrawingColors.Rgb(color));
    });

    void Line(int color) => Each(p =>
    {
        if (new FillFormat(p) is { Kind: FillSort.Patterned } fill)
            Behind(fill).Set(DrawingColors.Rgb(color));
    });

    public override VbaType Type => Described;
}

/// <summary>Border: the line around a shape or a piece of a chart, or the line it is.</summary>
sealed class DrawnBorderObject(VbaObject owner, LookPlaces places, bool charted = false) : LookPart(owner, places)
{
    /// <summary>The ways lines are broken, by the numbers of cells' borders, with those of drawings (measured: xlDash of a shape is msoLineLongDash).</summary>
    static readonly (int Style, int Dash)[] Styles = [(1, 1), (-4115, 7), (4, 5), (5, 6), (-4118, 3), (-4119, 1), (13, 5), (-4125, 10), (-4126, 10), (-4124, 3), (-4118, 11), (-4118, 2)];

    public static readonly VbaType Described = VbaType.Of<DrawnBorderObject>("Border", t =>
    {
        t.Property("Color", o => o.Counted(o.Told(p => o.Places.LineOf(p) is { } usual ? usual.Line ?? MixedChoice : o.Places.Automatic != null && !new LineFormat(p).Visible ? MixedChoice : new LineFormat(p).Fore.Value ?? 0, MixedColor)), (o, value) => o.Paint(DrawnColors.Of(value)));
        t.Property("ColorIndex", o => o.Told(p => o.Places.LineOf(p) != null ? Colors.Automatic : !new LineFormat(p).Visible ? Colors.None : p is NotePlace { Box.HasHintLine: true } ? DrawnInteriorObject.HintInk : Dml.Fill(p.Properties?.Element(Dml.A + "ln")) == null ? Colors.Automatic
            : DrawnColors.IndexOf(p.Book, new LineFormat(p).Fore, true) ?? Colors.None, Colors.None), (o, value) =>
        {
            switch (value.ToInt32())
            {
                case Colors.None or 0:
                    o.Each(p => new LineFormat(p).Visible = false);
                    break;
                case Colors.Automatic:
                    o.Each(Automatic);
                    break;
                default:
                    o.Paint(DrawnColors.OfIndex(o.Book, value, "Border"));
                    break;
            }
        });
        t.Property("LineStyle", o => o.Counted(o.Told(p => o.Places.LineOf(p) != null && p.Properties?.Element(Dml.A + "ln")?.Element(Dml.A + "prstDash") == null ? Colors.Automatic : new LineFormat(p) is var line && !line.Visible ? Colors.None : line.Dash is { } dash && Array.FindIndex(Styles, s => s.Dash == dash) is >= 0 and var place ? Styles[place].Style : 1, Colors.None)),
            (o, value) =>
        {
            o.Refuse("LineStyle");
            var number = value.Kind == VbaKind.Boolean ? value.ToBoolean() ? 1 : Colors.None : value.ToInt32();
            switch (number)
            {
                case Colors.None or 0:
                    o.Each(p => new LineFormat(p).Visible = false);
                    break;
                case Colors.Automatic:
                    o.Each(Automatic);
                    break;
                default:
                    var dash = Array.FindIndex(Styles, s => s.Style == number) is >= 0 and var place ? Styles[place].Dash : throw ExcelErrors.CannotSet("LineStyle", "Border");
                    o.Each(p =>
                    {
                        var line = new LineFormat(p);
                        line.Visible = true;
                        line.Dash = dash;
                    });
                    break;
            }
        });
        t.Property("Weight", o => o.Told(p => (p.Properties?.Element(Dml.A + "ln")?.Attribute("w") == null && o.Places.LineOf(p) is { } usual ? usual.Weight : new LineFormat(p).Weight ?? (Dml.Number(p.Properties?.Element(Dml.A + "ln"), "w") is { } width ? width / 12700 : 0.75)) switch { < 0.5 => 1, <= 1.2 => 2, <= 2.1 => -4138, _ => 4 }, 2) is var weight && o.IsOfNote ? 2d : weight, (o, value) =>
        {
            o.Refuse("Weight");
            // A line of a chart is as wide as those of files of old, which know the same four widths; for shapes one was measured (xlMedium, 1.35 points), the others lie around it.
            var points = value.ToInt32() switch { 1 => 0.25, 2 => o.Charted ? 1 : 0.75, -4138 => o.Charted ? 2 : 1.35, 4 => o.Charted ? 3 : 2.25, _ => throw ExcelErrors.CannotSet("Weight", "Border") };
            o.Each(p =>
            {
                var line = new LineFormat(p);
                if (!line.Visible)
                    line.Visible = true;
                line.Weight = points;
            });
        });
        t.Get("ThemeColor", o => o.Told(p => DrawingColors.ThemeNumber(new LineFormat(p).Fore.Element) is > 0 and var number ? number : throw ExcelErrors.CannotGet("ThemeColor", "Border"), MixedChoice));
        t.Let("ThemeColor", (o, value) =>
        {
            o.Refuse("ThemeColor");
            var number = value.ToInt32();
            o.Each(p => new LineFormat(p).Fore.Set(DrawingColors.Theme(number) ?? throw ExcelErrors.CannotSet("ThemeColor", "Border")));
        });
        t.Property("TintAndShade", o => o.Number(p => DrawingColors.Tint(new LineFormat(p).Fore.Element)), (o, value) =>
        {
            var tint = value.ToDouble() is >= -1 and <= 1 and var given ? given : throw ExcelErrors.CannotSet("TintAndShade", "Border");
            o.Each(p => new LineFormat(p).Fore.Alter(c => DrawingColors.SetTint(c, tint)));
        });
        t.Inherits(Shared);
    });

    bool Charted => charted;

    /// <summary>The line of a note's box takes nothing but a color through the old object (measured: vbaexcel3/30, Chosen).</summary>
    void Refuse(string member)
    {
        if (IsOfNote)
            throw ExcelErrors.CannotSet(member, "Border");
    }

    static void Automatic(FormatPlace place) => place.Change(() => place.Properties?.Elements(Dml.A + "ln").Remove());

    void Paint(int color) => Each(p =>
    {
        var line = new LineFormat(p);
        if (!line.Visible)
            line.Visible = true;
        line.Fore.Set(DrawingColors.Rgb(color));
    });

    public override VbaType Type => Described;
}

/// <summary>Characters: some letters of a text drawn on a sheet or in a chart, counted from 1.</summary>
sealed class DrawnCharactersObject(VbaObject owner, Workbook book, IReadOnlyList<TextSpan> spans) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<DrawnCharactersObject>("Characters", t =>
    {
        t.Property("Text As String", o => o.First.Read(), (o, value) => o.Write(value.ToText()));
        t.Property("Caption As String", o => o.First.Read(), (o, value) => o.Write(value.ToText()));
        t.Get("Count As Long", o => o.First.Now.Length);
        t.Method("Insert(String As String) As Variant", (o, a) =>
        {
            o.Write(a[0].ToText());
            return a[0].ToText();
        });
        t.Method("Delete As Variant", o =>
        {
            o.Write("");
            return VbaValue.Null;
        });
        t.Get("Font As Font", o => new DrawnFontObject(o, new LookPlaces(o.Book, o.Letters)));
        t.Property("PhoneticCharacters As String", _ => "", (_, _) => { });
        t.Harmless("PhoneticCharacters");
        t.Inherits(Shared);
    });

    /// <summary>Characters([Start], [Length]) of some texts; no length at all are all that follow, as in Excel (measured), unlike in cells.</summary>
    public static VbaObject Of(VbaObject owner, Workbook book, IReadOnlyList<DrawingText> texts, VbaArguments a)
    {
        var start = Math.Max(0, a.Whole(0, 1) - 1);
        return new DrawnCharactersObject(owner, book, [.. texts.Select(text => new TextSpan(text, start, a.Whole(1, 0) is > 0 and var length ? length : null))]);
    }

    TextSpan First => spans is [var first, ..] ? first : throw ExcelErrors.Failed();

    void Write(string text)
    {
        foreach (var span in spans)
            span.Write(text.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n').Replace('\n', '\r'));
    }

    IReadOnlyList<FormatPlace> Letters(bool changes) => [.. spans.SelectMany(s => s.Now is var (start, length) ? s.Text.Places(start, length, changes) : [])];

    public override VbaObject? Parent => owner;

    public override VbaType Type => Described;
}
