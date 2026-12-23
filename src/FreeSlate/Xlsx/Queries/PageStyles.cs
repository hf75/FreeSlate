using System.Globalization;
using System.Text;
using FreeSlate.Drawing;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Queries;

/// <summary>How a piece of a page looks: its font, and what holds for the line it stands in.</summary>
readonly record struct PageLook()
{
    /// <summary>The size in points; null for the one the workbook's cells have.</summary>
    public double? Size { get; init; }

    public string? Font { get; init; }
    public bool Bold { get; init; }
    public bool Italic { get; init; }
    public bool Underline { get; init; }
    public bool Strike { get; init; }
    public FontVerticalAlign Raised { get; init; }
    public uint? Color { get; init; }

    public HorizontalAlignment Horizontal { get; init; }

    /// <summary>Where the content of a table's cell stands in it; the middle where it says nothing (measured).</summary>
    public VerticalAlignment Vertical { get; init; } = VerticalAlignment.Center;

    public int Indent { get; init; }

    /// <summary>The angle the text is turned by, as a cell's format counts it.</summary>
    public int Rotation { get; init; }

    /// <summary>Whether a line outside of tables is more than text: its cell is aligned as a table's then (measured for headings, lists and paragraphs with an alignment).</summary>
    public bool Placed { get; init; }

    /// <summary>Whether blanks and line breaks stay as they are written.</summary>
    public bool Keep { get; init; }

    /// <summary>Whether a table's cell does not wrap its text.</summary>
    public bool OneLine { get; init; }

    /// <summary>Whether another piece has the same font.</summary>
    public bool SameFont(in PageLook other) =>
        (Size, Font, Bold, Italic, Underline, Strike, Raised, Color) == (other.Size, other.Font, other.Bold, other.Italic, other.Underline, other.Strike, other.Raised, other.Color);
}

/// <summary>A line at an edge of a cell.</summary>
readonly record struct PageEdge(BorderStyle Style, uint Color);

/// <summary>What an element of a page says of the cells it is made of: their color, number format and lines.</summary>
readonly record struct PageFrame(uint? Fill, string? Number, PageEdge? Left, PageEdge? Top, PageEdge? Right, PageEdge? Bottom);

/// <summary>
/// What the elements of a page and its style sheets say of looks, as far as Excel's web queries heed it (measured on pages
/// made for it, XlsxCheck make 46): the elements for headings, emphasis and fonts, their attributes, and rules of the page
/// for elements, classes and names. What a rule hides is shown all the same. A rule for a class is one for elements that name
/// this class alone, with nothing around it, and what a page says of its body is passed over (both measured).
/// </summary>
sealed class PageStyles
{
    /// <summary>The seven sizes a page counts fonts by, in points.</summary>
    static readonly double[] Sizes = [7.5, 10, 12, 13.5, 18, 24, 36];

    /// <summary>
    /// Which of the sizes the page's own text has: the second, but the third where it has 12 points. Sizes with a sign count
    /// from it, and the elements big and small are the next and the one before, whatever stands around them (measured).
    /// </summary>
    readonly int own;

    double Big => Sizes[own];

    double Small => Sizes[own - 2];

    readonly Dictionary<string, List<(string Property, string Value)>> rules = new(StringComparer.OrdinalIgnoreCase);

    readonly PageFonts fonts;

    /// <param name="normal">The size of the font of the workbook's cells.</param>
    public PageStyles(PageNode page, PageFonts fonts, double normal)
    {
        this.fonts = fonts;
        Normal = fonts.Size ?? normal;
        own = fonts.Size == 12 ? 3 : 2;
        foreach (var sheet in Within(page).Where(n => n.Name == "style"))
            Read(string.Concat(sheet.Children.Select(c => c.Text)));
    }

    /// <summary>The size text has that says nothing of it.</summary>
    double Normal { get; }

    /// <summary>The look of a page's text before anything is said.</summary>
    public PageLook Plain => new() { Size = fonts.Size };

    /// <summary>An element and all it holds, in the order of the page.</summary>
    public static IEnumerable<PageNode> Within(PageNode node)
    {
        var open = new Stack<PageNode>([node]);
        while (open.TryPop(out var one))
        {
            yield return one;
            for (var i = one.Children.Count - 1; i >= 0; i--)
                open.Push(one.Children[i]);
        }
    }

    /// <summary>Reads the rules of a style sheet that name an element, a class or a name alone; those for certain devices and all others are passed over.</summary>
    void Read(string sheet)
    {
        var made = new StringBuilder();
        for (var at = 0; at < sheet.Length;)
        {
            if (sheet.AsSpan(at).StartsWith("/*"))
                at = sheet.IndexOf("*/", at + 2, StringComparison.Ordinal) is >= 0 and var end ? end + 2 : sheet.Length;
            else if (sheet.AsSpan(at).StartsWith("<!--"))
                at += 4;
            else if (sheet.AsSpan(at).StartsWith("-->"))
                at += 3;
            else
                made.Append(sheet[at++]);
        }
        var text = made.ToString();
        for (var at = 0; text.IndexOf('{', at) is >= 0 and var open;)
        {
            var selector = text[at..open].Trim();
            // The rules at a media query stand in braces of their own.
            var (close, depth) = (open + 1, 1);
            for (; close < text.Length && depth > 0; close++)
                depth += text[close] switch { '{' => 1, '}' => -1, _ => 0 };
            var said = text[(open + 1)..(depth == 0 ? close - 1 : close)];
            at = close;
            if (selector.StartsWith('@') || said.Contains('{'))
                continue;
            var declared = Declarations(said);
            foreach (var one in selector.Split(',', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries))
            {
                if (one.AsSpan().IndexOfAny(" >+~:[*") >= 0)
                    continue;
                if (!rules.TryGetValue(one, out var list))
                    rules[one] = list = [];
                list.AddRange(declared);
            }
        }
    }

    /// <summary>The properties and their values between the braces of a rule, or of an element's own style.</summary>
    static List<(string, string)> Declarations(string text)
    {
        var made = new List<(string, string)>();
        var (from, quote, round) = (0, '\0', 0);
        for (var i = 0; i <= text.Length; i++)
        {
            var sign = i < text.Length ? text[i] : ';';
            if (i < text.Length && quote != '\0')
            {
                if (sign == '\\')
                    i++;
                else if (sign == quote)
                    quote = '\0';
                continue;
            }
            if (i < text.Length && sign is '"' or '\'')
                quote = sign;
            else if (sign == '(')
                round++;
            else if (sign == ')')
                round--;
            else if (sign == ';' && (round <= 0 || i >= text.Length))
            {
                var one = text[from..Math.Min(i, text.Length)];
                from = i + 1;
                if (one.IndexOf(':') is > 0 and var colon)
                {
                    var value = one[(colon + 1)..].Trim();
                    if (value.EndsWith("!important", StringComparison.OrdinalIgnoreCase))
                        value = value[..^10].TrimEnd();
                    made.Add((one[..colon].Trim().ToLowerInvariant(), value));
                }
            }
        }
        return made;
    }

    /// <summary>What the page's rules and its own style say of an element, the strongest last.</summary>
    IEnumerable<(string Property, string Value)> Said(PageNode element)
    {
        IEnumerable<(string, string)> made = [];
        void Add(string selector)
        {
            if (rules.TryGetValue(selector, out var list))
                made = made.Concat(list);
        }
        if (rules.Count > 0)
        {
            Add(element.Name);
            if (element["class"] is { Length: > 0 } named)
            {
                Add("." + named);
                Add(element.Name + "." + named);
            }
            if (element["id"] is { Length: > 0 } id)
            {
                Add("#" + id);
                Add(element.Name + "#" + id);
            }
        }
        return element["style"] is { Length: > 0 } own ? made.Concat(Declarations(own)) : made;
    }

    // ---------------------------------------------------------------- fonts and places

    /// <summary>The look of what an element holds.</summary>
    public PageLook Look(PageNode element, PageLook around)
    {
        if (element.Name is "html" or "body")
            return around;
        var left = around.Horizontal == HorizontalAlignment.General ? HorizontalAlignment.Left : around.Horizontal;
        var look = element.Name switch
        {
            "b" or "strong" => around with { Bold = true },
            "i" or "em" or "cite" or "dfn" or "var" => around with { Italic = true },
            "u" => around with { Underline = true },
            "s" or "strike" => around with { Strike = true },
            "big" => around with { Size = Big },
            "small" => around with { Size = Small },
            "tt" or "code" or "kbd" or "samp" => around with { Font = fonts.Fixed, Size = fonts.FixedSize },
            "pre" or "xmp" => around with { Font = fonts.Fixed, Size = fonts.FixedSize, Keep = true, OneLine = true, Placed = true },
            "sub" => around with { Raised = FontVerticalAlign.Subscript },
            "sup" => around with { Raised = FontVerticalAlign.Superscript },
            "h1" => around with { Size = 24, Bold = true, Placed = true },
            "h2" => around with { Size = 18, Bold = true, Placed = true },
            "h3" => around with { Size = 13.5, Bold = true, Placed = true },
            "h4" => around with { Size = 12, Bold = true, Placed = true },
            "h5" => around with { Size = 10, Bold = true, Placed = true },
            "h6" => around with { Size = 7.5, Bold = true, Placed = true },
            "th" => around with { Bold = true, Horizontal = HorizontalAlignment.Center },
            "caption" => around with { Horizontal = HorizontalAlignment.Center, OneLine = true },
            "center" => around with { Horizontal = HorizontalAlignment.Center, Placed = true },
            "address" => around with { Italic = true, Placed = true },
            "ul" or "ol" or "menu" or "dir" or "dd" or "blockquote" => around with { Horizontal = left, Indent = around.Indent + 1, Placed = true },
            "font" => Font(element, around),
            // Of what stands around it a table has the name of the font alone (measured).
            "table" => Plain with { Font = around.Font },
            _ => around,
        };
        if (element.Name is not ("table" or "img" or "caption") && element["align"] is { } place && Place(place) is { } horizontal and not HorizontalAlignment.Justify)
            look = look with { Horizontal = horizontal, Placed = true };
        if (element["valign"] is { } height && Height(height) is { } vertical)
            look = look with { Vertical = vertical };
        if (element["nowrap"] != null)
            look = look with { OneLine = true };
        foreach (var (property, value) in Said(element))
            look = Apply(look, around, property, value, element.Name);
        return look;
    }

    PageLook Font(PageNode element, PageLook look)
    {
        if (element["size"]?.Trim() is { Length: > 0 } size && int.TryParse(size, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var number))
        {
            var step = Math.Clamp(size[0] is '+' or '-' ? own + (long)number : number, 1, Sizes.Length);
            look = look with { Size = Sizes[step - 1] };
        }
        if (element["color"] is { } color && Color(color) is { } said)
            look = look with { Color = said };
        if (element["face"] is { } face && Family(face) is { } name)
            look = look with { Font = name };
        return look;
    }

    PageLook Apply(PageLook look, PageLook around, string property, string value, string name)
    {
        switch (property)
        {
            case "color":
                return Color(value) is { } color ? look with { Color = color } : look;
            case "font-weight":
                return look with { Bold = value.ToLowerInvariant() is "bold" or "bolder" || int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out var weight) && weight >= 600 };
            case "font-style":
                return look with { Italic = value.ToLowerInvariant() is "italic" or "oblique" };
            case "font-size":
                return Points(value, around.Size ?? Normal) is { } size ? look with { Size = size } : look;
            case "font-family":
                return Family(value) is { } family ? look with { Font = family } : look;
            case "font":
                return Shorthand(look, around, value);
            case "text-decoration" or "text-decoration-line":
                var lines = value.ToLowerInvariant();
                return look with { Underline = lines.Contains("underline"), Strike = lines.Contains("line-through") };
            case "text-align" when name != "table":
                return Place(value) is { } horizontal ? look with { Horizontal = horizontal, Placed = true } : look;
            case "vertical-align":
                if (value.Equals("sub", StringComparison.OrdinalIgnoreCase) || value.Equals("super", StringComparison.OrdinalIgnoreCase))
                    return look with { Raised = value.Length == 3 ? FontVerticalAlign.Subscript : FontVerticalAlign.Superscript };
                return Height(value) is { } vertical ? look with { Vertical = vertical } : look;
            case "padding" or "padding-left" or "padding-right" or "margin-left" when name is "td" or "th":
                // Nine pixels are one step of a cell's indent, whichever side they are said of (measured).
                var sides = value.Split(' ', StringSplitOptions.RemoveEmptyEntries);
                var steps = sides.Length == 0 ? 0 : (int)Math.Min(((Points(sides[^1], around.Size ?? Normal, 0) ?? 0) / 0.75 + 0.01) / 9, 250);
                return steps == 0 ? look : look with { Indent = steps, Horizontal = look.Horizontal == HorizontalAlignment.General ? HorizontalAlignment.Left : look.Horizontal };
            case "layout-flow" when value.StartsWith("vertical", StringComparison.OrdinalIgnoreCase):
                return look with { Rotation = 255 };
            case "mso-rotate" when int.TryParse(value, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var angle) && angle is >= -90 and <= 90:
                return look with { Rotation = angle };
            case "white-space":
                return value.ToLowerInvariant() switch
                {
                    "nowrap" => look with { OneLine = true, Keep = false },
                    "pre" => look with { OneLine = true, Keep = true },
                    "pre-wrap" => look with { Keep = true },
                    "normal" => look with { OneLine = false, Keep = false },
                    _ => look,
                };
            default:
                return look;
        }
    }

    /// <summary>A font in one: its style and weight, its size, then its name.</summary>
    PageLook Shorthand(PageLook look, PageLook around, string value)
    {
        look = look with { Bold = false, Italic = false };
        var words = value.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        for (var i = 0; i < words.Length; i++)
        {
            var word = words[i].ToLowerInvariant();
            if (word is "italic" or "oblique")
                look = look with { Italic = true };
            else if (word is "bold" or "bolder" || word is [>= '6' and <= '9', '0', '0'])
                look = look with { Bold = true };
            else if (Points(word.Split('/')[0], around.Size ?? Normal) is { } size && word is not [_, '0', '0'])
            {
                look = look with { Size = size };
                return Family(string.Join(' ', words.Skip(i + 1))) is { } family ? look with { Font = family } : look;
            }
        }
        return look;
    }

    static HorizontalAlignment? Place(string value) => value.Trim().ToLowerInvariant() switch
    {
        "left" => HorizontalAlignment.Left,
        "center" or "middle" => HorizontalAlignment.Center,
        "right" => HorizontalAlignment.Right,
        "justify" => HorizontalAlignment.Justify,
        _ => null,
    };

    static VerticalAlignment? Height(string value) => value.Trim().ToLowerInvariant() switch
    {
        "top" => VerticalAlignment.Top,
        "middle" or "center" => VerticalAlignment.Center,
        "bottom" => VerticalAlignment.Bottom,
        _ => null,
    };

    /// <summary>The first name of a list of fonts; for one that names a kind of fonts only the one Excel takes (measured but for fantasy).</summary>
    static string? Family(string value)
    {
        var first = value.Split(',')[0].Trim().Trim('"', '\'').Trim();
        return first.ToLowerInvariant() switch
        {
            "" or "fantasy" or "inherit" or "initial" or "system-ui" => null,
            "serif" => "Times New Roman",
            "sans-serif" => "Arial",
            "monospace" => "Courier New",
            "cursive" => "Comic Sans MS",
            _ => first.Length > 31 ? null : first,
        };
    }

    /// <summary>A length in points, or a word for a size (all measured); em, ex and per cent count from another.</summary>
    double? Points(string value, double of, double least = 1)
    {
        value = value.Trim().ToLowerInvariant();
        switch (value)
        {
            case "xx-small": return 8;
            case "x-small": return 10;
            case "small": return 12;
            case "medium": return 14;
            case "large": return 18;
            case "x-large": return 24;
            case "xx-large": return 36;
            case "smaller": return Small;
            case "larger": return Big;
        }
        var end = value.Length;
        while (end > 0 && !char.IsAsciiDigit(value[end - 1]) && value[end - 1] != '.')
            end--;
        if (!double.TryParse(value.AsSpan(0, end), NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out var number))
            return null;
        double? points = value[end..] switch
        {
            "pt" => number, "px" => number * 0.75, "in" => number * 72, "cm" => number * 72 / 2.54, "mm" => number * 72 / 25.4, "pc" => number * 12,
            "em" or "rem" => number * of, "ex" => number * of / 2, "%" => number * of / 100, _ => null,
        };
        return points >= least && points <= 409 ? Math.Round(points.Value * 4, MidpointRounding.AwayFromZero) / 4 : null;
    }

    /// <summary>A color as a page names it: #ff0000, #f00, rgb(255, 0, 0), red, and, as in old pages, without the #.</summary>
    static uint? Color(string value)
    {
        value = value.Trim();
        var digits = value.StartsWith('#') ? value[1..] : value;
        if (digits.Length is 3 or 6 && uint.TryParse(digits, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var number) && (value[0] == '#' || digits.Length == 6))
            return digits.Length == 6 ? number : (number >> 8) * 0x110000 | (number >> 4 & 15) * 0x1100 | (number & 15) * 0x11;
        if (value.StartsWith("rgb", StringComparison.OrdinalIgnoreCase) && value.IndexOf('(') is > 0 and var open)
        {
            var parts = value[(open + 1)..].TrimEnd(')', ' ').Split([',', ' ', '/'], StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length < 3)
                return null;
            uint made = 0;
            for (var i = 0; i < 3; i++)
            {
                var share = parts[i].EndsWith('%');
                if (!double.TryParse(parts[i].AsSpan().TrimEnd('%'), NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out var part))
                    return null;
                made = made << 8 | (uint)Math.Clamp(Math.Round(share ? part * 2.55 : part), 0, 255);
            }
            return made;
        }
        return PresetColors.Find(value) is { } named ? (uint)Math.Round(named.R * 255) << 16 | (uint)Math.Round(named.G * 255) << 8 | (uint)Math.Round(named.B * 255) : null;
    }

    // ---------------------------------------------------------------- cells

    /// <summary>What an element of a table says of its cells' colors, numbers and lines.</summary>
    public PageFrame Frame(PageNode element)
    {
        var frame = new PageFrame { Fill = element["bgcolor"] is { } color ? Color(color) : null };
        // The lines above, at the right, below and at the left, as style sheets count them.
        var sides = new Side[4];
        foreach (var (property, value) in Said(element))
        {
            switch (property)
            {
                case "background-color":
                    frame = frame with { Fill = Color(value) ?? frame.Fill };
                    break;
                case "background":
                    foreach (var word in Words(value))
                        frame = frame with { Fill = Color(word) ?? frame.Fill };
                    break;
                case "mso-number-format":
                    frame = frame with { Number = Number(value) };
                    break;
                case "border":
                    Array.Fill(sides, Line(value));
                    break;
                case "border-top":
                    sides[0] = Line(value);
                    break;
                case "border-right":
                    sides[1] = Line(value);
                    break;
                case "border-bottom":
                    sides[2] = Line(value);
                    break;
                case "border-left":
                    sides[3] = Line(value);
                    break;
                case "border-width" or "border-style" or "border-color":
                    var words = Words(value.ToLowerInvariant()).ToArray();
                    for (var i = 0; i < 4 && words.Length > 0; i++)
                    {
                        // A side of which nothing is said is as the one across, or as the first.
                        var word = words[i < words.Length ? i : Math.Max(i - 2, 0) < words.Length ? Math.Max(i - 2, 0) : 0];
                        if (property == "border-style")
                            sides[i].Style = word;
                        else if (property == "border-color")
                            sides[i].Color = Color(word) ?? 0;
                        else
                            sides[i].Width = Thickness(word);
                    }
                    break;
            }
        }
        return frame with { Top = Edge(sides[0]), Right = Edge(sides[1]), Bottom = Edge(sides[2]), Left = Edge(sides[3]) };
    }

    /// <summary>What a style sheet says of a line; one it says nothing of has no style.</summary>
    struct Side
    {
        public string? Style;

        /// <summary>The width in points; that of 1px where nothing is said (measured for a style alone).</summary>
        public double? Width;

        public uint Color;
    }

    /// <summary>The line of a table's attribute border: 1 is thin, 2 medium, more thick (measured).</summary>
    public PageEdge? Edge(PageNode table)
    {
        if (table["border"] is not { } said)
            return null;
        // The attribute without a number means 1.
        var width = int.TryParse(said.Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out var number) ? number : 1;
        var color = table["bordercolor"] is { } named ? Color(named) ?? 0 : 0;
        return width == 0 ? null : new PageEdge(width switch { 1 => BorderStyle.Thin, 2 => BorderStyle.Medium, _ => BorderStyle.Thick }, color);
    }

    static Side Line(string value)
    {
        var side = new Side { Style = "none" };
        foreach (var word in Words(value.ToLowerInvariant()))
        {
            if (word is "none" or "hidden" or "solid" or "dotted" or "dashed" or "double" or "groove" or "ridge" or "inset" or "outset")
                side.Style = word;
            else if (Thickness(word) is { } width)
                side.Width = width;
            else if (Color(word) is { } said)
                side.Color = said;
        }
        return side;
    }

    /// <summary>
    /// A line of a style sheet: 1px is of medium width and 2px thick (measured), half a point, as Excel's own pages have it, thin.
    /// Null for a side of which nothing is said, no line for one that is to have none.
    /// </summary>
    static PageEdge? Edge(Side side)
    {
        if (side.Style == null)
            return null;
        var width = side.Width ?? 0.75;
        if (side.Style is "none" or "hidden" || width <= 0)
            return new PageEdge(BorderStyle.None, 0);
        var (thin, medium) = (width <= 0.5, width <= 1);
        return new PageEdge(side.Style switch
        {
            "double" => BorderStyle.Double,
            "dotted" => thin ? BorderStyle.Hair : BorderStyle.Dotted,
            "dashed" => thin ? BorderStyle.Dashed : BorderStyle.MediumDashed,
            _ => thin ? BorderStyle.Thin : medium ? BorderStyle.Medium : BorderStyle.Thick,
        }, side.Color);
    }

    /// <summary>The width of a line in points; null for a word that is none.</summary>
    static double? Thickness(string word)
    {
        switch (word)
        {
            case "0": return 0;
            case "thin": return 0.75;
            case "medium": return 2.25;
            case "thick": return 3.75;
        }
        var unit = word.Length > 2 ? word[^2..] : "";
        return unit is "px" or "pt" && double.TryParse(word.AsSpan(0, word.Length - 2), NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out var number) ? unit == "px" ? number * 0.75 : number : null;
    }

    /// <summary>The words of a value, a function with its arguments being one.</summary>
    static IEnumerable<string> Words(string value)
    {
        var (from, round) = (0, 0);
        for (var i = 0; i <= value.Length; i++)
        {
            if (i < value.Length && value[i] == '(')
                round++;
            else if (i < value.Length && value[i] == ')')
                round--;
            if (i < value.Length && (value[i] != ' ' || round > 0))
                continue;
            if (i > from)
                yield return value[from..i];
            from = i + 1;
        }
    }

    /// <summary>
    /// A number format as pages of Excel have it ("0\.00", "\@"): what stands behind a backslash is the character itself, or,
    /// four digits, its number. Null for one that is none.
    /// </summary>
    static string? Number(string value)
    {
        value = value.Trim().Trim('"', '\'');
        var made = new StringBuilder();
        for (var i = 0; i < value.Length; i++)
        {
            if (value[i] != '\\' || i + 1 >= value.Length)
                made.Append(value[i]);
            else if (i + 4 < value.Length && ushort.TryParse(value.AsSpan(i + 1, 4), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var number) && value[i + 1] == '0')
            {
                made.Append((char)number);
                i += 4;
            }
            else
                made.Append(value[++i]);
        }
        var code = made.ToString();
        // The formats that have names there.
        code = code.ToLowerInvariant() switch
        {
            "general" or "" => "", "fixed" => "0.00", "standard" => "#,##0.00", "percent" => "0.00%", "scientific" => "0.00E+00",
            "short date" => "m/d/yyyy", "medium date" => "d-mmm-yy", "short time" => "h:mm", "long time" => "h:mm:ss", _ => code,
        };
        return code.Length > 0 && Formats.NumberFormat.TryParse(code, out _) ? code : null;
    }
}
