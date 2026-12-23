using System.Globalization;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Slicers;

using CellBorder = Styles.CellBorder;

/// <summary>
/// Excel's own styles for slicers and timelines, as Excel 16 writes them out when they are duplicated. Six at a time are
/// alike, in one of the theme's accents each; two more for slicers are gray and blue.
/// </summary>
static class BuiltinSlicerStyles
{
    /// <summary>
    /// What the styles make of each part. After the part's name: b bold; s and the size of the font; c and a color, the
    /// text's; f and a color, the fill's, or two for a gradient from the top down; sides (L left, R right, T top, B
    /// bottom) and the color of their thin lines. A color is the theme's ground (g), its text color (t) or the accent of
    /// the style (a), with a tint in percent, or six digits: red, green and blue.
    /// </summary>
    static readonly (string Name, int First, int Count, bool Timeline, string Parts)[] families =
    [
        ("SlicerStyleLight", 1, 6, false, "whole ct LRTB-a|head b ct B-a|on c#000000 fa+60 LRTB-#999999|on0 c#828282 fa+80 LRTB-#999999|off c#000000 f#FFFFFF LRTB-#CCCCCC|off0 c#959595 f#FFFFFF LRTB-#E0E0E0|" + Hovered),
        ("SlicerStyleDark", 1, 6, false, "whole ct LRTB-a|head b ct B-a|on cg fa LRTB-a|on0 ca-25 fa+60 LRTB-a+60|off c#000000 f#BFBFBF LRTB-#BFBFBF|off0 c#959595 f#D9D9D9 LRTB-#D9D9D9|" + Hovered),
        ("SlicerStyleOther", 1, 1, false, "whole ct LRTB-g-50|head b ct B-g-35|on c#000000 fg-35 LRTB-#999999|on0 ct fg-15 LRTB-#999999|off c#000000 f#FFFFFF LRTB-#CCCCCC|off0 c#959595 f#FFFFFF LRTB-#E0E0E0|" + Hovered),
        ("SlicerStyleOther", 2, 1, false, "whole ct|head b ct|on c#000000 f#A5C5EA>#DCE9F8 LRTB-#999999|on0 c#828282 fg-15 LRTB-#999999|off c#000000 f#F6F6F6>#E0E0E0 LRTB-#CCCCCC|off0 c#959595 f#F6F6F6 LRTB-#E0E0E0|" + Hovered),
        ("TimeSlicerStyleLight", 1, 6, true, "whole ct LRTB-a|head b s11 ct|label s10 ca-25|level s9 ct+50|upper s9 ct+50|lower s9 ct+50|in fa+60>a|out fg-15|gap fa+40"),
        ("TimeSlicerStyleDark", 1, 6, true, "whole ct LRTB-a|head b s11 ct|label s10 ca-25|level s9 ct+50|upper s9 ct+50|lower s9 ct+50|in fa>a-50|out fg-25|gap fa+40"),
    ];

    const string Hovered = "over c#000000 f#F8E162>#FCF7E0 LRTB-#999999|over0 c#000000 f#F8E162>#FCF7E0 LRTB-#999999|overon c#000000 f#F8E162>#FCF7E0 LRTB-#999999|overon0 c#000000 f#F8E162>#FCF7E0 LRTB-#999999";

    static readonly Dictionary<string, SlicerStyle?> known = new(StringComparer.OrdinalIgnoreCase);

    public static IReadOnlyList<string> Names { get; } = Listed(timeline: false);

    public static IReadOnlyList<string> TimelineNames { get; } = Listed(timeline: true);

    static List<string> Listed(bool timeline) => [.. families.Where(f => f.Timeline == timeline).SelectMany(f => Enumerable.Range(f.First, f.Count), (f, n) => f.Name + n.ToString(CultureInfo.InvariantCulture))];

    /// <summary>One of Excel's styles by its name; null where Excel has none of that name for slicers, or for timelines.</summary>
    public static SlicerStyle? Find(string name, bool timeline)
    {
        lock (known)
        {
            if (known.TryGetValue(name, out var style))
                return style?.ForTimelines == timeline ? style : null;
            foreach (var family in families)
            {
                if (family.Timeline == timeline && name.StartsWith(family.Name, StringComparison.OrdinalIgnoreCase)
                    && int.TryParse(name.AsSpan(family.Name.Length), NumberStyles.None, CultureInfo.InvariantCulture, out var number) && number >= family.First && number < family.First + family.Count)
                    return known[name] = Read(family.Name, number, timeline, family.Parts);
            }
            return null;
        }
    }

    static SlicerStyle Read(string family, int number, bool timeline, string parts)
    {
        var accent = 3 + number;
        var style = new SlicerStyle(family + number.ToString(CultureInfo.InvariantCulture), timeline) { Builtin = true };
        foreach (var part in parts.Split('|'))
        {
            var words = part.Split(' ');
            bool? bold = null;
            double? size = null;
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
                    case 's':
                        size = int.Parse(word.AsSpan(1), CultureInfo.InvariantCulture);
                        break;
                    case 'c':
                        text = Color(word.AsSpan(1), accent);
                        break;
                    case 'f' when word.IndexOf('>') is >= 0 and var to:
                        fill = new CellFill { Gradient = new GradientFill { Degree = 90, Stops = [new GradientStop(0, Color(word.AsSpan(1, to - 1), accent)), new GradientStop(1, Color(word.AsSpan(to + 1), accent))] } };
                        break;
                    case 'f':
                    {
                        var color = Color(word.AsSpan(1), accent);
                        fill = new CellFill { Pattern = FillPattern.Solid, Foreground = color, Background = color };
                        break;
                    }
                    default:
                    {
                        var end = word.IndexOf('-');
                        var edge = new BorderEdge(BorderStyle.Thin, Color(word.AsSpan(end + 1), accent));
                        border = new CellBorder
                        {
                            Left = word.AsSpan(0, end).Contains('L') ? edge : default,
                            Right = word.AsSpan(0, end).Contains('R') ? edge : default,
                            Top = word.AsSpan(0, end).Contains('T') ? edge : default,
                            Bottom = word.AsSpan(0, end).Contains('B') ? edge : default,
                        };
                        break;
                    }
                }
            }
            style[PartOf(words[0])] = new DifferentialFormat { Bold = bold, FontSize = size, FontColor = text, Fill = fill, Border = border };
        }
        return style;
    }

    static StyleColor Color(ReadOnlySpan<char> text, int accent)
    {
        if (text[0] == '#')
            return StyleColor.FromRgb(uint.Parse(text[1..], NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture));
        var index = text[0] switch { 'g' => 0, 't' => 1, _ => accent };
        return StyleColor.FromTheme(index, text.Length > 1 ? int.Parse(text[1..], NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture) / 100.0 : 0);
    }

    static SlicerStylePart PartOf(string word) => word switch
    {
        "whole" => SlicerStylePart.Whole,
        "head" => SlicerStylePart.Header,
        "off" => SlicerStylePart.UnselectedItemWithData,
        "off0" => SlicerStylePart.UnselectedItemWithNoData,
        "on" => SlicerStylePart.SelectedItemWithData,
        "on0" => SlicerStylePart.SelectedItemWithNoData,
        "over" => SlicerStylePart.HoveredUnselectedItemWithData,
        "over0" => SlicerStylePart.HoveredUnselectedItemWithNoData,
        "overon" => SlicerStylePart.HoveredSelectedItemWithData,
        "overon0" => SlicerStylePart.HoveredSelectedItemWithNoData,
        "label" => SlicerStylePart.SelectionLabel,
        "level" => SlicerStylePart.TimeLevel,
        "upper" => SlicerStylePart.PeriodLabel1,
        "lower" => SlicerStylePart.PeriodLabel2,
        "in" => SlicerStylePart.SelectedTimeBlock,
        "out" => SlicerStylePart.UnselectedTimeBlock,
        "gap" => SlicerStylePart.SelectedTimeBlockSpace,
        _ => throw new FormatException(word),
    };
}
