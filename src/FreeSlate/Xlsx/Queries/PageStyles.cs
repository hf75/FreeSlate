using System.Globalization;
using System.Text;
using FreeSlate.Drawing;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Queries;

/// <summary>How a piece of a page looks: its font, and what holds for the line it stands in.</summary>
readonly record struct PageLook()
{
    /// <summary>The size in points: a page's text has 10 where it says nothing (measured).</summary>
    public double Size { get; init; } = 10;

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
/// for elements, classes and names. What a rule hides is shown all the same.
/// </summary>
sealed class PageStyles
{
    /// <summary>The seven sizes a page counts fonts by, in points.</summary>
    static readonly double[] Sizes = [7.5, 10, 12, 13.5, 18, 24, 36];

    /// <summary>
    /// The font of text whose letters are all as wide. Excel takes the one of its settings for pages, whatever that is on a
    /// computer; this is what the setting is to begin with.
    /// </summary>
    const string Fixed = "Courier New";

    readonly Dictionary<string, List<(string Property, string Value)>> rules = new(StringComparer.OrdinalIgnoreCase);

    public PageStyles(PageNode page)
    {
        foreach (var sheet in Within(page).Where(n => n.Name == "style"))
            Read(string.Concat(sheet.Children.Select(c => c.Text)));
    }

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
            var classes = element["class"]?.Split([' ', '\t', '\r', '\n'], StringSplitOptions.RemoveEmptyEntries) ?? [];
            foreach (var one in classes)
                Add("." + one);
            foreach (var one in classes)
                Add(element.Name + "." + one);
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
        var look = element.Name switch
        {
            "b" or "strong" => around with { Bold = true },
            "i" or "em" or "cite" or "dfn" or "var" => around with { Italic = true },
            "u" => around with { Underline = true },
            "s" or "strike" => around with { Strike = true },
            "big" => around with { Size = Step(around.Size, 1) },
            "small" => around with { Size = Step(around.Size, -1) },
            "tt" or "code" or "kbd" or "samp" => around with { Font = Fixed },
            "pre" or "xmp" => around with { Font = Fixed, Keep = true, Placed = true },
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
            "ul" or "ol" or "menu" or "dir" or "dd" or "blockquote" => around with { Horizontal = HorizontalAlignment.Left, Indent = around.Indent + 1, Placed = true },
            "font" => Font(element, around),
            // A table begins anew with places, not with fonts.
            "table" => around with { Horizontal = HorizontalAlignment.General, Vertical = VerticalAlignment.Center, Indent = 0, Placed = false, OneLine = false, Keep = false },
            _ => around,
        };
        if (element.Name is not ("table" or "img" or "caption") && element["align"] is { } place && Place(place) is { } horizontal)
            look = look with { Horizontal = horizontal, Placed = true };
        if (element["valign"] is { } height && Height(height) is { } vertical)
            look = look with { Vertical = vertical };
        if (element["nowrap"] != null)
            look = look with { OneLine = true };
        foreach (var (property, value) in Said(element))
            look = Apply(look, around, property, value, element.Name);
        return look;
    }

    static PageLook Font(PageNode element, PageLook look)
    {
        if (element["size"]?.Trim() is { Length: > 0 } size && int.TryParse(size, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var number))
        {
            // With a sign the size counts from that of the page's text, the second.
            var step = Math.Clamp(size[0] is '+' or '-' ? 2 + (long)number : number, 1, Sizes.Length);
            look = look with { Size = Sizes[step - 1] };
        }
        if (element["color"] is { } color && Color(color) is { } said)
            look = look with { Color = said };
        if (element["face"] is { } face && Family(face) is { } name)
            look = look with { Font = name };
        return look;
    }

    static double Step(double size, int by)
    {
        var nearest = 0;
        for (var i = 1; i < Sizes.Length; i++)
        {
            if (Math.Abs(Sizes[i] - size) < Math.Abs(Sizes[nearest] - size))
                nearest = i;
        }
        return Sizes[Math.Clamp(nearest + by, 0, Sizes.Length - 1)];
    }

    static PageLook Apply(PageLook look, PageLook around, string property, string value, string name)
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
                return Points(value, around.Size) is { } size ? look with { Size = size } : look;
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
    static PageLook Shorthand(PageLook look, PageLook around, string value)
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
            else if (Points(word.Split('/')[0], around.Size) is { } size && word is not [_, '0', '0'])
            {
                look = look with { Size = size };
                return Family(string.Join(' ', words.Skip(i + 1))) is { } family ? look with { Font = family } : look;
            }
        }
        return look;
    }

    static HorizontalAlignment? Place(string value) => value.Trim().ToLowerInvariant() switch
    {
        "left" or "start" => HorizontalAlignment.Left,
        "center" or "middle" => HorizontalAlignment.Center,
        "right" or "end" => HorizontalAlignment.Right,
        "justify" => HorizontalAlignment.Justify,
        _ => null,
    };

    static VerticalAlignment? Height(string value) => value.Trim().ToLowerInvariant() switch
    {
        "top" => VerticalAlignment.Top,
        "middle" or "center" => VerticalAlignment.Center,
        "bottom" or "baseline" => VerticalAlignment.Bottom,
        _ => null,
    };

    /// <summary>The first name of a list of fonts; null for one that names a kind of fonts only.</summary>
    static string? Family(string value)
    {
        var first = value.Split(',')[0].Trim().Trim('"', '\'').Trim();
        return first.ToLowerInvariant() switch
        {
            "" or "serif" or "sans-serif" or "cursive" or "fantasy" or "inherit" or "initial" or "system-ui" => null,
            "monospace" => Fixed,
            _ => first.Length > 31 ? null : first,
        };
    }

    /// <summary>A length in points; em, ex and per cent count from another.</summary>
    static double? Points(string value, double of)
    {
        value = value.Trim().ToLowerInvariant();
        switch (value)
        {
            case "xx-small" or "x-small": return Sizes[0];
            case "small": return Sizes[1];
            case "medium": return Sizes[2];
            case "large": return Sizes[3];
            case "x-large": return Sizes[4];
            case "xx-large": return Sizes[5];
            case "smaller": return Step(of, -1);
            case "larger": return Step(of, 1);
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
        return points is >= 1 and <= 409 ? Math.Round(points.Value * 4, MidpointRounding.AwayFromZero) / 4 : null;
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
        foreach (var (property, value) in Said(element))
        {
            switch (property)
            {
                case "background-color":
                    frame = frame with { Fill = Color(value) ?? frame.Fill };
                    break;
                case "background":
                    foreach (var word in value.Contains('(') ? [value] : value.Split(' '))
                        frame = frame with { Fill = Color(word) ?? frame.Fill };
                    break;
                case "mso-number-format":
                    frame = frame with { Number = Number(value) };
                    break;
                case "border":
                    var all = Edge(value);
                    frame = frame with { Left = all, Top = all, Right = all, Bottom = all };
                    break;
                case "border-left":
                    frame = frame with { Left = Edge(value) };
                    break;
                case "border-top":
                    frame = frame with { Top = Edge(value) };
                    break;
                case "border-right":
                    frame = frame with { Right = Edge(value) };
                    break;
                case "border-bottom":
                    frame = frame with { Bottom = Edge(value) };
                    break;
            }
        }
        return frame;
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

    /// <summary>
    /// A line of a style sheet: 1px is of medium width and 2px thick (measured), half a point, as Excel's own pages have it, thin.
    /// None for a side without one.
    /// </summary>
    static PageEdge? Edge(string value)
    {
        var (width, style, color) = (2.25, "none", 0u);
        foreach (var word in Words(value.ToLowerInvariant()))
        {
            if (word is "none" or "hidden" or "solid" or "dotted" or "dashed" or "double" or "groove" or "ridge" or "inset" or "outset")
                style = word;
            else if (word is "thin" or "medium" or "thick")
                width = word switch { "thin" => 0.75, "medium" => 2.25, _ => 3.75 };
            else if (word == "0")
                width = 0;
            else if (Width(word) is { } points)
                width = points;
            else if (Color(word) is { } said)
                color = said;
        }
        if (style is "none" or "hidden" || width <= 0)
            return new PageEdge(BorderStyle.None, 0);
        var (thin, medium) = (width <= 0.5, width <= 1);
        return new PageEdge(style switch
        {
            "double" => BorderStyle.Double,
            "dotted" => thin ? BorderStyle.Hair : BorderStyle.Dotted,
            "dashed" => thin ? BorderStyle.Dashed : BorderStyle.MediumDashed,
            _ => thin ? BorderStyle.Thin : medium ? BorderStyle.Medium : BorderStyle.Thick,
        }, color);
    }

    static double? Width(string word)
    {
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
