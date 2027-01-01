using FreeSlate.Drawing;
using FreeSlate.Equations;
using FreeSlate.Text;

namespace FreeSlate.Docx.Layout;

/// <summary>
/// Sets the functions of EQ fields as Word does (catalog: field.evaluation; measured with docx/local/eq-*, eqb-*, eqf-*,
/// eqh-*, eqi-* and eqt-* in eleven fonts and sixteen sizes): letters keep their size however deep they stand; fractions,
/// arrays and stacked scripts lie round half the ascent of the function's font; radicals, brackets and signs are as high
/// as what they hold, to half a point; every line is 0.72 pt wide. Word builds them in the pixels of a printer of 600 dpi,
/// with the heights GDI gives its fonts there, which are a pixel or two more than those of its lines of text; only the
/// signs take their sizes from the latter.
/// </summary>
sealed class EqLayout(RunStyles styles, FontResolver fonts)
{
    const double Pen = 0.72, Pixel = 72 / 600d;

    /// <summary>The place of a piece of Symbol's brackets within its size: how far its cell and its strokes reach.</summary>
    const double CellAscent = 1.0054, CellDescent = 0.2197, Stroke = 1.007;

    /// <summary>
    /// The equation of nodes standing in a line of text. An array of fewer elements than columns that stands by itself
    /// keeps its room but shows nothing (docx/local/eqa-12: \a\co3(1,2,3) where elements part at ";").
    /// </summary>
    public Equation Of(IReadOnlyList<EqField.Node> nodes)
    {
        sizes.Clear();
        measuring = true;
        var line = Row(nodes);
        measuring = false;
        var drawn = nodes is [EqField.Function { Name: 'a' } array] && array.Number("co") > array.Arguments.Count ? new ListItem() : Row(nodes);
        return new(Boxed(drawn, line.Width, line.Ascent, line.Descent));
    }

    /// <summary>
    /// How large the signs are, in the order they are made: found in a first run with the heights of lines of text, which the
    /// formula's line has too.
    /// </summary>
    readonly Queue<double> sizes = new();

    bool measuring;

    /// <summary>Nodes one after the other on a baseline, as high as the lines of their fonts.</summary>
    ListItem Row(IEnumerable<EqField.Node> nodes)
    {
        var row = new ListItem();
        double x = 0, above = double.NegativeInfinity, below = double.NegativeInfinity;
        foreach (var node in nodes)
        {
            var item = node is EqField.Character letter ? Letter(letter.Value, letter.Format) : Function((EqField.Function)node);
            var raise = node is EqField.Character ? StyleOf(((EqField.Character)node).Value, ((EqField.Character)node).Format).Raise : 0;
            row.Children.Add((item, x, -raise));
            x += item.Width;
            above = Math.Max(above, item.Ascent + raise);
            below = Math.Max(below, item.Descent - raise);
        }
        return Boxed(row, x, row.Children.Count > 0 ? above : 0, row.Children.Count > 0 ? below : 0);
    }

    static ListItem Boxed(ListItem list, double width, double ascent, double descent)
    {
        (list.Width, list.Ascent, list.Descent) = (width, ascent, descent);
        return list;
    }

    RunStyle StyleOf(char c, RunFormat format)
    {
        var style = styles.Character(format, c);
        return !style.Font.Data.HasGlyph(c) && styles.Fallback(style, c) is { } fallback ? fallback : style;
    }

    GlyphItem Letter(char c, RunFormat format) => Letter(c, StyleOf(c, format));

    GlyphItem Letter(char c, RunStyle style, double? size = null)
    {
        var (font, em) = (style.Font.Data, size ?? style.Size);
        var (above, below) = measuring || font.EastAsian ? WordFonts.LineMetrics(font, em, style.LineHeights) : Heights(font, em);
        var glyph = font.GlyphFor(c);
        return new GlyphItem
        {
            Font = font, Glyph = glyph, Size = em, Color = style.Color, Text = c.ToString(), Character = (c, 0),
            Width = font.GlyphAdvance(glyph) * em / font.UnitsPerEm, Ascent = above, Descent = below,
        };
    }

    static int Ppem(double size) => (int)Math.Round(size / Pixel, MidpointRounding.AwayFromZero);

    /// <summary>What GDI says of a font's lines on that printer: the ascent with the room between lines over it, and the descent.</summary>
    static (double Above, double Below) Heights(FontData font, double size)
    {
        var (ascent, descent) = font.GdiMetrics(Ppem(size));
        var (above, below, gap) = font.Hhea;
        var leading = Math.Round(Math.Max(0, gap - (font.WinAscent + font.WinDescent - above - below)) * Ppem(size), MidpointRounding.AwayFromZero);
        return ((ascent + leading) * Pixel, descent * Pixel);
    }

    /// <summary>The height over the baseline that fractions, arrays and stacks lie round: half the ascent of the function's font.</summary>
    double Axis(EqField.Function function) => styles.Style(function.Format, WordSlot.Ascii) is var style ? style.Font.Data.GdiMetrics(Ppem(style.Size)).Ascent / 2 * Pixel : 0;

    RgbColor Color(EqField.Function function) => styles.Style(function.Format, WordSlot.Ascii).Color;

    static double Height(MathItem item) => item.Ascent + item.Descent;

    /// <summary>How large a sign is that is to be as high as something: in half points.</summary>
    double Sized(double height)
    {
        if (!measuring)
            return sizes.Dequeue();
        var size = Math.Round(height * 2, MidpointRounding.AwayFromZero) / 2;
        sizes.Enqueue(size);
        return size;
    }

    MathItem Function(EqField.Function function) => function.Name switch
    {
        'a' => Array(function, [.. function.Arguments.Select(Row)], (int)Math.Max(1, function.Number("co") ?? 1), function.Last("al", "ac", "ar") ?? "ac"),
        'b' => Bracket(function, Row(function.Arguments[0])),
        'd' => Displacement(function, Row(function.Arguments[0])),
        'f' => Fraction(function, Row(function.Arguments[0]), Row(function.Arguments[1])),
        'i' => Integral(function, Row(function.Arguments[0]), Row(function.Arguments[1]), Row(function.Arguments[2])),
        'o' => Overstrike(function, [.. function.Arguments.Select(Row)]),
        'r' => Radical(function, function.Arguments.Count > 1 ? Row(function.Arguments[0]) : null, Row(function.Arguments[^1])),
        's' => function.Arguments.Count > 1 ? Array(function, [.. function.Arguments.Select(Row)], 1, "al") : Script(function, Row(function.Arguments[0])),
        'x' => Box(function, Row(function.Arguments[0])),
        _ => Row(EqField.Listed(function)),
    };

    /// <summary>\f: the numerator's descent on the bar, the denominator's line under it, the bar as wide as the wider of them; a point more below.</summary>
    ListItem Fraction(EqField.Function function, ListItem numerator, ListItem denominator)
    {
        var axis = Axis(function);
        var width = Math.Max(numerator.Width, denominator.Width);
        var fraction = new ListItem();
        fraction.Children.Add((numerator, (width - numerator.Width) / 2, -(axis + numerator.Descent)));
        fraction.Children.Add((Line(function, width, axis), 0, 0));
        fraction.Children.Add((denominator, (width - denominator.Width) / 2, -(axis - Pixel - denominator.Ascent)));
        return Boxed(fraction, width, axis + Height(numerator), 1 + Height(denominator) - axis);
    }

    /// <summary>A line lying at a height over the baseline.</summary>
    RuleItem Line(EqField.Function function, double width, double height) =>
        new() { Color = Color(function), Width = width, Ascent = height + Pen / 2, Descent = Pen / 2 - height };

    /// <summary>
    /// \a and \s of several elements: rows of columns, each as high and wide as its largest, round the axis; \vs points
    /// between the rows, \hs points beside every column, on the side its elements do not stand at.
    /// </summary>
    ListItem Array(EqField.Function function, List<ListItem> cells, int columns, string align)
    {
        var (down, across) = (function.Number("vs") ?? 0, function.Number("hs") ?? 0);
        var rows = cells.Chunk(columns).ToList();
        var widths = Enumerable.Range(0, columns).Select(c => rows.Where(r => c < r.Length).Select(r => r[c].Width).DefaultIfEmpty().Max()).ToList();
        var heights = rows.Select(r => (Above: r.Max(c => c.Ascent), Below: r.Max(c => c.Descent))).ToList();
        var height = heights.Sum(h => h.Above + h.Below) + down * (rows.Count - 1);
        var top = Axis(function) + height / 2;
        var array = new ListItem();
        var y = top;
        for (var r = 0; r < rows.Count; r++)
        {
            double x = 0;
            for (var c = 0; c < rows[r].Length; c++)
            {
                var free = widths[c] - rows[r][c].Width;
                array.Children.Add((rows[r][c], x + (align == "al" ? 0 : align == "ar" ? free + across : (free + across) / 2), -(y - heights[r].Above)));
                x += widths[c] + across;
            }
            y -= heights[r].Above + heights[r].Below + down;
        }
        return Boxed(array, widths.Sum() + across * columns, top, height - top);
    }

    /// <summary>
    /// \s of one element: raised by \up or lowered by \do (2 points where they say no number, the last of them counting),
    /// 3 points up without them; \ai and \di make its line higher above and below.
    /// </summary>
    static ListItem Script(EqField.Function function, ListItem content)
    {
        var raise = EqField.Raise(function);
        var script = new ListItem();
        script.Children.Add((content, 0, -raise));
        return Boxed(script, content.Width, Math.Max(0, content.Ascent + raise) + (function.Number("ai", 2) ?? 0), Math.Max(0, content.Descent - raise) + (function.Number("di", 2) ?? 0));
    }

    /// <summary>\d: so far to the right (\fo) or back (\ba), with a line on the baseline where \li asks for it.</summary>
    ListItem Displacement(EqField.Function function, ListItem content)
    {
        var by = function.Last("fo", "ba") is { } way ? (way == "fo" ? 1 : -1) * (function.Number(way) ?? 0) : 0;
        var moved = new ListItem();
        if (function.Last("li") != null && by != 0)
            moved.Children.Add((Line(function, Math.Abs(by), 0), Math.Min(0, by), 0));
        moved.Children.Add((content, by, 0));
        return Boxed(moved, by + content.Width, content.Ascent, content.Descent);
    }

    /// <summary>\o: elements over each other, as wide as the widest, centered or by \al, \ar; \ad spreads the letters of the narrower ones.</summary>
    static ListItem Overstrike(EqField.Function function, List<ListItem> elements)
    {
        var width = elements.Max(e => e.Width);
        var align = function.Last("al", "ac", "ar", "ad") ?? "ac";
        var over = new ListItem();
        foreach (var element in elements)
        {
            var free = width - element.Width;
            var spread = align == "ad" && free > 0 && Spread(element, free);
            over.Children.Add((element, spread || align == "al" ? 0 : align == "ar" ? free : free / 2, 0));
        }
        return Boxed(over, width, elements.Max(e => e.Ascent), elements.Max(e => e.Descent));
    }

    /// <summary>Spreads the letters of a row, or of the one element a script holds, by so much; false for a single letter.</summary>
    static bool Spread(ListItem row, double free)
    {
        if (row.Children is [(ListItem only, _, _)])
        {
            if (!Spread(only, free))
                return false;
        }
        else
        {
            if (row.Children.Count < 2)
                return false;
            for (var i = 1; i < row.Children.Count; i++)
                row.Children[i] = row.Children[i] with { X = row.Children[i].X + free * i / (row.Children.Count - 1) };
        }
        row.Width += free;
        return true;
    }

    /// <summary>\x: lines round the element, 4 points of room on all sides: at its line's top and bottom, 1 point from the left end and 2 from the right one.</summary>
    ListItem Box(EqField.Function function, ListItem content)
    {
        var all = function.Last("to", "bo", "le", "ri") == null;
        bool Has(string side) => all || function.Last(side) != null;
        var width = content.Width + 8;
        var (left, right, top, bottom) = (1.0, width - 1.92, content.Ascent + 0.24, -content.Descent - 0.12);
        var box = new ListItem();
        if (Has("to"))
            box.Children.Add((Line(function, right - left, top), left, 0));
        if (Has("bo"))
            box.Children.Add((Line(function, right - left, bottom), left, 0));
        foreach (var (side, x) in new[] { ("le", left), ("ri", right) })
        {
            if (Has(side))
                box.Children.Add((new RuleItem { Color = Color(function), Width = Pen, Ascent = top + Pen / 2, Descent = Pen / 2 - bottom }, x - Pen / 2, 0));
        }
        box.Children.Add((content, 4, 0));
        return Boxed(box, width, content.Ascent + 4, content.Descent + 4);
    }

    /// <summary>
    /// \r: a sign of three strokes and a bar over the radicand, its foot on the radicand's descent, 2 points of room
    /// above; the index stands on the sign's short stroke, which it moves to the right.
    /// </summary>
    ListItem Radical(EqField.Function function, ListItem? index, ListItem radicand)
    {
        var size = Sized(Height(radicand));
        var foot = -radicand.Descent;
        var radical = new ListItem();
        double sign = 0;
        var above = radicand.Ascent + 2;
        if (index != null)
        {
            var before = 0.9 + 0.277 * size;
            sign = Math.Max(0, 1 + index.Width - before);
            radical.Children.Add((index, sign + before - index.Width, -(foot + 0.5565 * size + index.Descent)));
            above = Math.Max(above, foot + Height(index) + 0.75 * Height(radicand) + 2);
        }
        var bar = sign + 0.5475 * size;
        radical.Children.Add((new StrokeItem
        {
            Color = Color(function), Thickness = Pen, Width = bar + radicand.Width,
            Points = [(sign, foot + size / 2), (sign + 0.1095 * size, foot + 0.5565 * size), (sign + 0.382 * size, foot), (bar, foot + size), (bar + radicand.Width, foot + size)],
        }, 0, 0));
        radical.Children.Add((radicand, bar + 1, 0));
        return Boxed(radical, bar + 1 + radicand.Width, above, radicand.Descent);
    }

    /// <summary>\b: the element between brackets as high as it (\lc, \rc and \bc choose them, parentheses by default).</summary>
    ListItem Bracket(EqField.Function function, ListItem content)
    {
        char? left = '(', right = ')';
        if (function.Last("lc", "rc", "bc") != null)
        {
            (left, right) = (null, null);
            foreach (var (name, value) in function.Options)
            {
                if (value.Length == 0)
                    continue;
                if (name is "lc" or "bc")
                    left = value[0];
                if (name is "rc")
                    right = value[0];
                if (name is "bc")
                    right = value[0] switch { '(' => ')', '[' => ']', '{' => '}', '<' => '>', var c => c };
            }
        }
        var list = new ListItem();
        double x = 0, below = content.Descent;
        void Add(char? sign)
        {
            if (sign is not { } c)
                return;
            var (item, foot) = Sign(function, c, content);
            list.Children.Add((item, x, 0));
            x += item.Width;
            below = Math.Max(below, foot);
        }
        Add(left);
        list.Children.Add((content, x, 0));
        x += content.Width;
        Add(right);
        return Boxed(list, x, content.Ascent, below);
    }

    /// <summary>
    /// A bracket as high as an element: the character itself at that size, centered on the element, its room hanging from
    /// the element's top; parentheses, square brackets, braces and bars over 22 points of Symbol's pieces.
    /// </summary>
    (MathItem Item, double Foot) Sign(EqField.Function function, char c, ListItem content)
    {
        var size = Sized(Height(content));
        if (size > 22 && Pieces.TryGetValue(c, out var pieces) && Built(function, c, pieces, content.Ascent - 1, -content.Descent) is { } built)
            return (built, content.Descent);
        var style = StyleOf(c, function.Format);
        var font = style.Font.Data;
        var letter = Letter(c, style, size);
        var list = new ListItem();
        list.Children.Add((letter, 0, -((content.Ascent - content.Descent) / 2 - (font.WinAscent - font.WinDescent) / 2 * size)));
        return (Boxed(list, letter.Width, content.Ascent, content.Descent), size * (font.WinAscent + font.WinDescent) - content.Ascent);
    }

    /// <summary>The pieces Symbol builds signs of: top, middle (braces only), extension and bottom.</summary>
    static readonly Dictionary<char, (int Top, int Middle, int Extension, int Bottom)> Pieces = new()
    {
        ['('] = (0xF0E6, 0, 0xF0E7, 0xF0E8), [')'] = (0xF0F6, 0, 0xF0F7, 0xF0F8),
        ['['] = (0xF0E9, 0, 0xF0EA, 0xF0EB), [']'] = (0xF0F9, 0, 0xF0FA, 0xF0FB),
        ['{'] = (0xF0EC, 0xF0ED, 0xF0EF, 0xF0EE), ['}'] = (0xF0FC, 0xF0FD, 0xF0EF, 0xF0FE),
        ['|'] = (0xF0EF, 0, 0xF0EF, 0xF0EF), ['∫'] = (0xF0F3, 0, 0xF0F4, 0xF0F5),
    };

    /// <summary>
    /// A sign of Symbol's pieces from a top to a bottom: of 12 points, of 18 over 48 and of 24 over 72 (a brace of 9 up to
    /// 33), as many extensions between as leave no gap; null where there is no such font.
    /// </summary>
    ListItem? Built(EqField.Function function, char c, (int Top, int Middle, int Extension, int Bottom) pieces, double top, double bottom, double? least = null)
    {
        if (fonts.TryResolveFamily("Symbol", false, false)?.Data is not { } font || font.GlyphFor(pieces.Top) == 0 || font.GlyphFor(pieces.Extension) == 0)
            return null;
        var height = top + 1 - bottom;
        var size = height > 72.25 ? 24 : height > 48.25 ? 18 : height > 33.25 || pieces.Middle == 0 ? 12 : 9;
        var color = Color(function);
        var (first, last) = (top - CellAscent * size, bottom + CellDescent * size);
        // The two ends of a low integral stay so far apart, round the same middle.
        if (least is { } apart && first - last < apart)
            (first, last) = ((first + last + apart) / 2, (first + last - apart) / 2);
        var sign = new ListItem();
        double width = 0;
        void Piece(int code, double y, string? text = null)
        {
            var glyph = font.GlyphFor(code);
            width = Math.Max(width, font.GlyphAdvance(glyph) * (double)size / font.UnitsPerEm);
            sign.Children.Add((new GlyphItem { Font = font, Glyph = glyph, Size = size, Color = color, Text = text }, 0, -y));
        }
        void Between(double upper, double lower)
        {
            var (reach, step) = (Stroke * size, Stroke * size - 1);
            var count = 0;
            while ((count == 0 ? upper - lower : (upper - lower - (count - 1) * step) / 2) > reach)
                count++;
            for (var i = 0; i < count; i++)
                Piece(pieces.Extension, (upper + lower + (count - 1) * step) / 2 - i * step);
        }
        Piece(pieces.Top, first, c.ToString());
        if (pieces.Middle != 0)
        {
            var middle = (first + last) / 2 + 0.5;
            Between(first, middle);
            Piece(pieces.Middle, middle);
            Between(middle, last);
        }
        else
            Between(first, last);
        Piece(pieces.Bottom, last);
        return Boxed(sign, width, first + CellAscent * size, CellDescent * size - last);
    }

    /// <summary>
    /// \i: an integral (\su a sum, \pr a product, \fc\c a character of the text's size, \vc\c one as high as the
    /// integrand) with its limits below and above it, centered on it and reaching over the integrand, or with \in beside it.
    /// </summary>
    ListItem Integral(EqField.Function function, ListItem lower, ListItem upper, ListItem integrand)
    {
        var beside = function.Last("in") != null;
        var least = beside ? 0.8 * (Height(lower) + Height(upper)) : 0;
        var height = Math.Max(Height(integrand), least);
        var middle = (integrand.Ascent - integrand.Descent) / 2;
        var kind = function.Last("su", "pr", "fc", "vc");
        var given = kind is "fc" or "vc" ? function.Options.Last(o => o.Name == kind).Value : "";
        MathItem sign;
        double foot, head;
        if (given.Length > 0)
        {
            var style = StyleOf(given[0], function.Format);
            var letter = Letter(given[0], style, kind == "vc" ? Sized(height) : style.Size);
            var y = middle - 0.453 * letter.Size;
            var list = new ListItem();
            list.Children.Add((letter, 0, -y));
            (head, foot) = (y + style.Font.Data.WinAscent * letter.Size, y - style.Font.Data.WinDescent * letter.Size);
            sign = Boxed(list, letter.Width, head, -foot);
        }
        else if (kind == null && Built(function, '∫', Pieces['∫'], middle + height / 2 - 1 - 0.09 * Pieced(height), middle - height / 2 - 0.05 * Pieced(height), 3) is { } built)
            (sign, head, foot) = (built, built.Ascent, -built.Descent);
        else
        {
            (int Code, char Text) symbol = kind == "su" ? (0xF0E5, '∑') : kind == "pr" ? (0xF0D5, '∏') : (0xF0F2, '∫');
            var size = Sized(height);
            GlyphItem letter;
            if (fonts.TryResolveFamily("Symbol", false, false)?.Data is { } font && font.GlyphFor(symbol.Code) is var glyph && glyph != 0)
                letter = new GlyphItem { Font = font, Glyph = glyph, Size = size, Color = Color(function), Text = symbol.Text.ToString(), Width = font.GlyphAdvance(glyph) * size / font.UnitsPerEm };
            else
                letter = Letter(symbol.Text, StyleOf(symbol.Text, function.Format), size);
            var y = middle - 0.381 * size;
            var list = new ListItem();
            list.Children.Add((letter, 0, -y));
            (head, foot) = (y + 0.81 * size, y - CellDescent * size);
            sign = Boxed(list, letter.Width, y + CellAscent * size, -foot);
        }
        var whole = new ListItem();
        if (beside)
        {
            whole.Children.Add((sign, 0, 0));
            var up = head - AscentOf(upper);
            whole.Children.Add((upper, sign.Width, -up));
            whole.Children.Add((lower, sign.Width, -foot));
            var x = sign.Width + Math.Max(lower.Width, upper.Width);
            whole.Children.Add((integrand, x, 0));
            return Boxed(whole, x + integrand.Width, Math.Max(Math.Max(integrand.Ascent, sign.Ascent), up + upper.Ascent), Math.Max(Math.Max(integrand.Descent, sign.Descent), lower.Descent - foot));
        }
        var start = Math.Max(0, (Math.Max(lower.Width, upper.Width) - sign.Width) / 2);
        if (kind == null)
            head = Math.Max(head, integrand.Ascent - 1);
        whole.Children.Add((sign, start, 0));
        whole.Children.Add((upper, start + (sign.Width - upper.Width) / 2, -(head + upper.Descent)));
        whole.Children.Add((lower, start + (sign.Width - lower.Width) / 2, -(foot - lower.Ascent)));
        whole.Children.Add((integrand, start + sign.Width, 0));
        // Without limits there is a little room for them still.
        return Boxed(whole, start + sign.Width + integrand.Width, Math.Max(integrand.Ascent, head) + Math.Max(3, Height(upper)), Math.Max(integrand.Descent, -foot) + Math.Max(5, Height(lower)));
    }

    /// <summary>How large the pieces of an integral are, which lie a little lower than those of brackets.</summary>
    static double Pieced(double height) => height > 72.25 ? 24 : height > 48.25 ? 18 : 12;

    /// <summary>How far the letters of a row reach over its baseline without the gap between lines.</summary>
    static double AscentOf(ListItem row) =>
        row.Children.Select(c => c.Item is GlyphItem letter ? letter.Font.WinAscent * letter.Size - c.Y : c.Item.Ascent - c.Y).DefaultIfEmpty().Max();
}
