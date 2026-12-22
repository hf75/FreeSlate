using System.Globalization;

namespace FreeSlate.Xlsx.Styles;

/// <summary>
/// Excel's own styles for tables and pivot tables, as Excel 16 writes them out when they are duplicated. Seven at a time
/// belong together: the first in black, white and gray, the other six alike in one of the theme's accents each.
/// </summary>
static class BuiltinTableStyles
{
    /// <summary>
    /// What the styles make of each part. After the part's name: b bold; c and a color, the text's; f and a color, the
    /// fill's; sides (L left, R right, T top, B bottom, V and H the lines inside), the line's weight (- thin, = medium,
    /// # thick, : double) and its color. A color is a ground of the theme (g), its text color (t), the accent of the
    /// style (a) or the next one (n), or a color of the theme by its number, with a tint in percent.
    /// </summary>
    static readonly (string Name, int First, int Count, string Parts)[] families =
    [
        ("TableStyleLight", 1, 1, "all ct TB-t|head b ct B-t|total b ct T-t|first b ct|last b ct|row1 fg-15|col1 fg-15"),
        ("TableStyleLight", 2, 6, "all ca-25 TB-a|head b ca-25 B-a|total b ca-25 T-a|first b ca-25|last b ca-25|row1 fa+80|col1 fa+80"),
        ("TableStyleLight", 8, 1, "all ct LRTB-t|head b cg ft|total b ct T:t|first b ct|last b ct|row1 T-t|row2 T-t|col1 L-t|col2 L-t"),
        ("TableStyleLight", 9, 6, "all ct LRTB-a|head b cg fa|total b ct T:a|first b ct|last b ct|row1 T-a|row2 T-a|col1 L-a|col2 L-a"),
        ("TableStyleLight", 15, 1, "all ct LRTBVH-t|head b ct B=t|total b ct T:t|first b ct|last b ct|row1 fg-15|col1 fg-15"),
        ("TableStyleLight", 16, 6, "all ct LRTBVH-a|head b ct B=a|total b ct T:a|first b ct|last b ct|row1 fa+80|col1 fa+80"),
        ("TableStyleMedium", 1, 1, "all ct LRTBH-t|head b cg ft|total b ct T:t|first b ct|last b ct|row1 fg-15|col1 fg-15"),
        ("TableStyleMedium", 2, 6, "all ct LRTBH-a+40|head b cg fa|total b ct T:a|first b ct|last b ct|row1 fa+80|col1 fa+80"),
        ("TableStyleMedium", 8, 1, "all ct fg-15 VH-g|head b cg ft B#g|total b cg ft T#g|first b cg ft|last b cg ft|row1 fg-35|col1 fg-35"),
        ("TableStyleMedium", 9, 6, "all ct fa+80 VH-g|head b cg fa B#g|total b cg fa T#g|first b cg fa|last b cg fa|row1 fa+60|col1 fa+60"),
        ("TableStyleMedium", 15, 1, "all ct LRVH-t TB=t|head b cg ft B=t|total T:t|first b cg ft|last b cg ft|row1 fg-15|col1 fg-15"),
        ("TableStyleMedium", 16, 6, "all ct TB=t|head b cg fa B=t|total T:t|first b cg fa|last b cg fa|row1 fg-15|col1 fg-15"),
        ("TableStyleMedium", 22, 1, "all ct fg-15 LRTBVH-t|head b ct|total b ct T=t|first b ct|last b ct|row1 fg-35|col1 fg-35"),
        ("TableStyleMedium", 23, 6, "all ct fa+80 LRTBVH-a+40|head b ct|total b ct T=a|first b ct|last b ct|row1 fa+60|col1 fa+60"),
        ("TableStyleDark", 1, 1, "all cg ft+45|head b cg ft B=g|total b cg ft+15 T=g|first b cg ft+25 R=g|last b cg ft+25 L=g|row1 ft+25|col1 ft+25"),
        ("TableStyleDark", 2, 6, "all cg fa|head b cg ft B=g|total b cg fa-50 T=g|first b cg fa-25 R=g|last b cg fa-25 L=g|row1 fa-25|col1 fa-25"),
        ("TableStyleDark", 8, 1, "all fg-15|head cg ft|total b ct T:t|first b ct|last b ct|row1 fg-35|col1 fg-35"),
        ("TableStyleDark", 9, 3, "all fa+80|head cg fn|total b ct T:t|first b ct|last b ct|row1 fa+60|col1 fa+60"),
        ("PivotStyleLight", 1, 1, "all ct H-g-15|head b ct TB-t+50|total b ct fg TB-t+50|row1 fg-15 TB-g-35|col1 fg-15 LRTBVH-g-35|sub1 b ct|sub2 b ct+50|rowhead1 b ct|rowhead2 b ct+50|label TB-t+50|value TB-t+50"),
        ("PivotStyleLight", 2, 1, "all ct H-a+80|head b ct TB-a|total b ct fg TB-a|row1 fa+80 TB-a+60|col1 fa+80 LRTBVH-a+60|sub1 b ct|sub2 ca|rowhead1 b ct|rowhead2 ca|label TB-a|value TB-a"),
        ("PivotStyleLight", 3, 5, "all ct H-a+80|head b ct TB-a|total b ct fg TB-a|row1 fa+80 TB-a+60|col1 fa+80 LRTBVH-a+60|sub1 b ct|sub2 b ca|rowhead1 b ct|rowhead2 b ca|label TB-a|value TB-a"),
        ("PivotStyleLight", 8, 1, "all ct H-g-15|head b ct LRTB=t+50 H-g|total b ct LRTB=t+50|first R-t+50|row1 LRTB-g-35|col1 LRTB-g-45|sub1 b ct fg-15 TB-g-35|sub2 b ct|colhead2 T-g-35|rowhead1 b ct fg-15 B-g|rowhead2 b ct"),
        ("PivotStyleLight", 9, 6, "all ca-25 H-a+80|head b ct LRTB=a H-g|total b ct LRTB=a|first R-a|row1 LRTB-a+60|col1 LRTB-a|sub1 b ct fa+80 TB-a+60|sub2 b ct|colhead2 T-a+80|colhead3 T-a+80|rowhead1 b ct fa+80 B-g|rowhead2 b ct"),
        ("PivotStyleLight", 15, 1, "head b ct fg-15 B-g-35|total b ct fg-15 T-g-35|row1 fg-15|col1 fg-15 LR-g-25|subcol1 fg-15|sub1 b ct TB-t+50|sub2 b ct|rowhead1 b ct B-g-35|rowhead2 b ct|label fg-15 B-g-35|value fg-15 B-g-35"),
        ("PivotStyleLight", 16, 6, "head b ct fa+80 B-a+40|total b ct fa+80 T-a+40|row1 fg-15|col1 fg-15 LR-g-25|subcol1 fg-15|sub1 b ct TB-a|sub2 b ct|rowhead1 b ct B-a+40|rowhead2 b ct|label fa+80 B-a+40|value fa+80 B-a+40"),
        ("PivotStyleLight", 22, 1, "all ct LRTBV-t+50|head b ct B-t+50|total b ct T-t+50|first b ct|row1 fg-15 TB-t+50|col1 fg-15|subcol1 b ct LR-g-35|sub1 b ct|sub2 b ct|label b ct"),
        ("PivotStyleLight", 23, 6, "all ca-25 LRTBV-a|head ca-25 B-a|total ca-25 T-a|first ca-25|row1 fa+80 TB-t+50|col1 fa+80|subcol1 ca-25|sub1 ca-25|sub2 ca-25|label ca-25"),
        ("PivotStyleMedium", 1, 1, "all ct H-g-15|head cg ft+50 H-t+50|total b ct T:t+50|row1 TBH-t+50|col1 LR-t+50|corner b cg|sub1 b cg fg-35|sub2 b ct fg-15|colhead1 B-g-15|rowhead1 cg fg-35 BH-g-15|rowhead2 fg-15 B-g-15|label TB-g-15|value TB-g-15"),
        ("PivotStyleMedium", 2, 6, "all ct H-a+80|head cg fa-25 H-a-25|total b ct T:a-25|row1 TBH-a-25|col1 LR-a-25|corner b cg|sub1 b cg fa+40|sub2 b ct fg-15|colhead1 B-a+60|rowhead1 cg fa+40 B-a+80 H-a+40|rowhead2 fa+80 B-a|label TB-a+80|value TB-a+80"),
        ("PivotStyleMedium", 8, 1, "all ct|head b cg ft+50 T=t+50|total b ct T-t B=t+50|row1 TBH-g-25|col1 LR=g-15|subcol1 b ct LRTB=g-25|sub1 b ct fg-25|sub2 b ct|rowhead1 b ct fg-15|rowhead2 b ct|label fg-15|value fg-15"),
        ("PivotStyleMedium", 9, 6, "all ct|head b cg fa T=a-25|total b ct T-a-25 B=a-25|row1 TBH-a+40|col1 LR-a+40|subcol1 b ct LRTB=a+60|sub1 b ct fa+60|sub2 b ct|rowhead1 b ct fa+80|rowhead2 b ct|label fa+80|value fa+80"),
        ("PivotStyleMedium", 15, 1, "all ct fg-5 LRV-g-15|head cg ft|total cg ft|row1 fg-15 TB-g-25|col1 fg-15 LR-g-25|subcol1 ct fg-25 LRT-g-35|sub1 b ct B-g-25|sub2 b ct+50|rowhead1 b ct|rowhead2 b ct+50|rowhead3 b ct|label TB-t|value TB-t"),
        ("PivotStyleMedium", 16, 6, "all ct fa+80 LRV-a+60|head cg ft|total cg ft|row1 fa+80 TB-a+60|col1 fa+80 LR-a+60|subcol1 ct fa+60 LRT-a+40|sub1 b ct B-a+60|sub2 b ct+50|rowhead1 b ct|rowhead2 b ct+50|rowhead3 b ct|label TB-t|value TB-t"),
        ("PivotStyleMedium", 22, 1, "all ct+50 fg-15 V-g|head b ct+50 B-g|total b ct+50|first b ct+50 fg-25|row2 fg-25|col2 fg-25|sub1 b ct|sub2 b ct|rowhead1 b ct|label b ct+50 fg-25"),
        ("PivotStyleMedium", 23, 6, "all ca-25 fa+80 V-g|head b ca-25 B-g|total b ca-25|first b ca-25 fa+60|row2 fa+60|col2 fa+60|sub1 b ct|sub2 b ct|rowhead1 b ct|label b ca-25 fa+60"),
        ("PivotStyleDark", 1, 1, "all ct fg-25 H-g-15|head b cg ft+50 B-g H-t+50|total b cg ft+50|row2 fg-35|col2 LR-g-15|sub1 b ct B-g-35|rowhead1 b ct fg-15 TB-g-35|rowhead2 b ct|label b cg ft+50 H-t+50|value cg ft+50 H-t+50"),
        ("PivotStyleDark", 2, 6, "all ct fa+60 H-a+80|head b cg fa-50 B-a H-a-50|total b cg fa-50|row2 fa+40|col2 LR-a+80|sub1 b ct B-a+80|rowhead1 b ct fa+80 TB-a+40|rowhead2 b ct|label b cg fa-50 H-a-50|value cg fa-50 H-a-50"),
        ("PivotStyleDark", 8, 1, "all ct fg-15 LRTB=t+50|head b cg ft+25|total b cg ft+25|row2 TB-g-25|col1 LR-g-45|col2 LR-g-45|sub1 b ct fg-25|colhead2 T=g-25|colhead3 T=g-25|rowhead1 b ct fg-25 B=g-15|rowhead2 b ct|label LTB=t+50|value RTB=t+50"),
        ("PivotStyleDark", 9, 6, "all ct fa+80 LRTB=t+50|head b cg ft+25|total b cg ft+25|row2 TB-a+60|col1 LR-a+40|col2 LR-a+40|sub1 b ct fa+60|colhead2 T=a+80|colhead3 T=a+80|rowhead1 b ct fa+60 B=a+80|rowhead2 b ct|label LTB=t+50|value RTB=t+50"),
        ("PivotStyleDark", 15, 1, "all cg-15 fg-45|head b cg ft|total b cg ft|row1 TB-g-35|col1 LR-g-25|subcol1 ft+50 LRTB-g-35|sub1 b cg|colhead1 B-g-35|rowhead1 b cg ft+50 B-4+80|rowhead2 b cg|label b cg"),
        ("PivotStyleDark", 16, 6, "all ca+80 fa|head b cg ft|total b cg ft|row1 TB-a+40|col1 LR-a+40|subcol1 fa-25 LRTB-a+40|sub1 b cg|colhead1 B-a+40|rowhead1 b cg fa-25|rowhead2 b cg|label b cg"),
        ("PivotStyleDark", 22, 1, "all cg-15 fg-50 V-g|head ft+50 B=g|total b cg T=g|first ft+50|row2 fg-45|col2 fg-45|corner b cg|sub1 b cg-15|sub2 b ct|rowhead1 b cg|rowhead2 b cg|label ft+50"),
        ("PivotStyleDark", 23, 6, "all ca+80 fa V-g|head fa-25 B=g|total b cg T=g|first fa-25|row2 fa+40|col2 fa+40|corner b cg|sub1 ca+80|sub2 b cg|rowhead1 b cg|rowhead2 b cg|label fa-25"),
    ];

    static readonly Dictionary<string, TableStyle?> known = new(StringComparer.OrdinalIgnoreCase);

    public static IReadOnlyList<string> Names { get; } = [.. families.SelectMany(f => Enumerable.Range(f.First, f.Count), (f, n) => f.Name + n.ToString(CultureInfo.InvariantCulture))];

    /// <summary>One of Excel's styles by its name; null where Excel has none of that name.</summary>
    public static TableStyle? Find(string name)
    {
        lock (known)
        {
            if (known.TryGetValue(name, out var style))
                return style;
            foreach (var family in families)
            {
                if (name.StartsWith(family.Name, StringComparison.OrdinalIgnoreCase) && int.TryParse(name.AsSpan(family.Name.Length), NumberStyles.None, CultureInfo.InvariantCulture, out var number)
                    && number >= family.First && number < family.First + family.Count)
                {
                    style = Read(family.Name, number, family.Parts);
                    break;
                }
            }
            return style == null ? null : known[name] = style;
        }
    }

    static TableStyle Read(string family, int number, string parts)
    {
        var table = family.StartsWith('T');
        // Of seven styles the second to the seventh are in the accents 1 to 6; the last three dark ones for tables in two accents each.
        var accent = family == "TableStyleDark" && number > 8 ? 4 + (number - 9) * 2 : (number - 1) % 7 + 3;
        var style = new TableStyle(family + number.ToString(CultureInfo.InvariantCulture)) { Builtin = true, ForTables = table, ForPivotTables = !table };
        foreach (var part in parts.Split('|'))
        {
            var words = part.Split(' ');
            bool? bold = null;
            StyleColor? text = null;
            CellFill? fill = null;
            CellBorder? border = null;
            foreach (var word in words.AsSpan(1))
            {
                switch (word[0])
                {
                    case 'b':
                        bold = true;
                        break;
                    case 'c':
                        text = Color(word.AsSpan(1), accent);
                        break;
                    case 'f':
                    {
                        var color = Color(word.AsSpan(1), accent);
                        fill = new CellFill { Pattern = FillPattern.Solid, Foreground = color, Background = color };
                        break;
                    }
                    default:
                    {
                        var end = word.IndexOfAny(['-', '=', '#', ':']);
                        var weight = word[end] switch { '-' => BorderStyle.Thin, '=' => BorderStyle.Medium, '#' => BorderStyle.Thick, _ => BorderStyle.Double };
                        var edge = new BorderEdge(weight, Color(word.AsSpan(end + 1), accent));
                        border ??= new CellBorder();
                        foreach (var side in word.AsSpan(0, end))
                        {
                            border = side switch
                            {
                                'L' => border with { Left = edge },
                                'R' => border with { Right = edge },
                                'T' => border with { Top = edge },
                                'B' => border with { Bottom = edge },
                                'V' => border with { Vertical = edge },
                                _ => border with { Horizontal = edge },
                            };
                        }
                        break;
                    }
                }
            }
            style[PartOf(words[0])] = new DifferentialFormat { Bold = bold, FontColor = text, Fill = fill, Border = border };
        }
        return style;
    }

    static StyleColor Color(ReadOnlySpan<char> text, int accent)
    {
        var index = text[0] switch { 'g' => 0, 't' => 1, 'a' => accent, 'n' => accent + 1, var digit => digit - '0' };
        return StyleColor.FromTheme(index, text.Length > 1 ? int.Parse(text[1..], NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture) / 100.0 : 0);
    }

    static TableStylePart PartOf(string word) => word switch
    {
        "all" => TableStylePart.WholeTable,
        "head" => TableStylePart.HeaderRow,
        "total" => TableStylePart.TotalRow,
        "first" => TableStylePart.FirstColumn,
        "last" => TableStylePart.LastColumn,
        "row1" => TableStylePart.FirstRowStripe,
        "row2" => TableStylePart.SecondRowStripe,
        "col1" => TableStylePart.FirstColumnStripe,
        "col2" => TableStylePart.SecondColumnStripe,
        "corner" => TableStylePart.FirstHeaderCell,
        "subcol1" => TableStylePart.FirstSubtotalColumn,
        "sub1" => TableStylePart.FirstSubtotalRow,
        "sub2" => TableStylePart.SecondSubtotalRow,
        "colhead1" => TableStylePart.FirstColumnSubheading,
        "colhead2" => TableStylePart.SecondColumnSubheading,
        "colhead3" => TableStylePart.ThirdColumnSubheading,
        "rowhead1" => TableStylePart.FirstRowSubheading,
        "rowhead2" => TableStylePart.SecondRowSubheading,
        "rowhead3" => TableStylePart.ThirdRowSubheading,
        "label" => TableStylePart.PageFieldLabels,
        "value" => TableStylePart.PageFieldValues,
        _ => throw new FormatException(word),
    };
}
